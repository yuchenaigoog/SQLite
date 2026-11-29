"use strict";

const BUILTIN_DATASETS = {
  products: {
    id: "products",
    label: "商品庫存",
    endpoint: "/api/products",
    searchPlaceholder: "搜尋商品編號、名稱、分類或說明...",
    filter1Key: "category",
    filter1Label: "分類",
    filter1AllLabel: "全部分類",
    filter2Key: "status",
    filter2Label: "狀態",
    filter2AllLabel: "全部狀態",
    columns: [
      { key: "sku", label: "商品編號", className: "mono" },
      { key: "name", label: "商品名稱" },
      { key: "category", label: "分類" },
      { key: "price", label: "單價 (NT$)", className: "num", format: formatCurrency },
      { key: "stock", label: "庫存", className: "num" },
      { key: "status", label: "狀態", badge: productStatusBadge },
      { key: "updated_at", label: "更新時間", className: "mono" },
    ],
    detailFields: [
      { key: "sku", label: "商品編號" },
      { key: "name", label: "商品名稱" },
      { key: "category", label: "分類" },
      { key: "price", label: "單價", format: formatCurrency },
      { key: "stock", label: "庫存數量" },
      { key: "status", label: "狀態" },
      { key: "updated_at", label: "更新時間" },
      { key: "description", label: "商品說明" },
    ],
    kpis: (summary) => [
      { label: "商品總筆數", value: summary.total_products ?? 0 },
      { label: "低庫存警示", value: summary.low_stock_count ?? 0 },
      { label: "總庫存件數", value: summary.total_stock ?? 0 },
    ],
  },
  customers: {
    id: "customers",
    label: "客戶資料",
    endpoint: "/api/customers",
    searchPlaceholder: "搜尋客戶編號、聯絡人、公司、電話、Email 或備註...",
    filter1Key: "tier",
    filter1Label: "等級",
    filter1AllLabel: "全部等級",
    filter2Key: "city",
    filter2Label: "城市",
    filter2AllLabel: "全部城市",
    columns: [
      { key: "code", label: "客戶編號", className: "mono" },
      { key: "name", label: "聯絡人" },
      { key: "company", label: "公司名稱" },
      { key: "tier", label: "等級", badge: customerTierBadge },
      { key: "city", label: "城市" },
      { key: "phone", label: "電話", className: "mono" },
      { key: "created_at", label: "建檔日期", className: "mono" },
    ],
    detailFields: [
      { key: "code", label: "客戶編號" },
      { key: "name", label: "聯絡人" },
      { key: "company", label: "公司名稱" },
      { key: "tier", label: "客戶等級" },
      { key: "city", label: "所在城市" },
      { key: "phone", label: "聯絡電話" },
      { key: "email", label: "電子郵件" },
      { key: "created_at", label: "建檔日期" },
      { key: "notes", label: "備註" },
    ],
    kpis: (summary) => [
      { label: "客戶總數", value: summary.total_customers ?? 0 },
      { label: "VIP 客戶數", value: summary.vip_count ?? 0 },
      { label: "涵蓋城市數", value: summary.city_count ?? 0 },
    ],
  },
};

const state = {
  user: null,
  adminUsers: [],
  adminModels: [],
  mode: "search",
  dataset: "products",
  customDatasets: [],
  customFilters: [],
  q: "",
  filter1: "",
  filter2: "",
  sort: "id",
  order: "asc",
  page: 1,
  pageSize: 8,
  totalPages: 1,
  items: [],
  importAnalysis: null,
  importSelectedSheetIdx: 0,
  importColumnTypes: {},
  importAiResult: null,
  batchPlan: null,
  batchGroupDrafts: {},
  lastCommittedDatasetKey: null,
  aiHistory: [],
  latestAiAnswer: "",
};

const els = {
  loginView: document.getElementById("login-view"),
  appView: document.getElementById("app-view"),
  loginForm: document.getElementById("login-form"),
  signupToggle: document.getElementById("signup-toggle"),
  registerForm: document.getElementById("register-form"),
  registerUsername: document.getElementById("register-username"),
  registerDisplayName: document.getElementById("register-display-name"),
  registerPassword: document.getElementById("register-password"),
  registerError: document.getElementById("register-error"),
  registerSuccess: document.getElementById("register-success"),
  registerSubmit: document.getElementById("register-submit"),
  username: document.getElementById("username"),
  password: document.getElementById("password"),
  loginError: document.getElementById("login-error"),
  loginSubmit: document.getElementById("login-submit"),
  homeBrandBtn: document.getElementById("home-brand-btn"),
  modeBadge: document.getElementById("mode-badge"),
  homeBtn: document.getElementById("home-btn"),
  aiNavBtn: document.getElementById("ai-nav-btn"),
  importNavBtn: document.getElementById("import-nav-btn"),
  usersNavBtn: document.getElementById("users-nav-btn"),
  usersNavCount: document.getElementById("users-nav-count"),
  userDisplay: document.getElementById("user-display"),
  logoutBtn: document.getElementById("logout-btn"),
  searchView: document.getElementById("search-view"),
  resultsView: document.getElementById("results-view"),
  importView: document.getElementById("import-view"),
  aiView: document.getElementById("ai-view"),
  usersView: document.getElementById("users-view"),
  usersBackHomeBtn: document.getElementById("users-back-home-btn"),
  adminCreateUserForm: document.getElementById("admin-create-user-form"),
  adminNewUsername: document.getElementById("admin-new-username"),
  adminNewDisplayName: document.getElementById("admin-new-display-name"),
  adminNewPassword: document.getElementById("admin-new-password"),
  adminNewRole: document.getElementById("admin-new-role"),
  adminNewModel: document.getElementById("admin-new-model"),
  adminUserMessage: document.getElementById("admin-user-message"),
  adminCreateUserSubmit: document.getElementById("admin-create-user-submit"),
  adminUsersBody: document.getElementById("admin-users-body"),
  adminUsersEmpty: document.getElementById("admin-users-empty"),
  adminPendingBanner: document.getElementById("admin-pending-banner"),
  datasetTabs: document.getElementById("dataset-tabs"),
  kpiGrid: document.getElementById("kpi-grid"),
  searchPanelTitle: document.getElementById("search-panel-title"),
  searchForm: document.getElementById("search-form"),
  searchInput: document.getElementById("search-input"),
  filter1Group: document.getElementById("filter-1-group"),
  filter1Label: document.getElementById("filter-1-label"),
  filter1: document.getElementById("filter-1"),
  filter2Group: document.getElementById("filter-2-group"),
  filter2Label: document.getElementById("filter-2-label"),
  filter2: document.getElementById("filter-2"),
  viewAllBtn: document.getElementById("view-all-btn"),
  clearFormBtn: document.getElementById("clear-form-btn"),
  searchError: document.getElementById("search-error"),
  backToSearchBtn: document.getElementById("back-to-search-btn"),
  resetToSearchBtn: document.getElementById("reset-to-search-btn"),
  activeCriteria: document.getElementById("active-criteria"),
  tableError: document.getElementById("table-error"),
  tableHead: document.getElementById("table-head"),
  tableBody: document.getElementById("table-body"),
  emptyState: document.getElementById("empty-state"),
  emptyBackBtn: document.getElementById("empty-back-btn"),
  paginationInfo: document.getElementById("pagination-info"),
  prevPageBtn: document.getElementById("prev-page-btn"),
  nextPageBtn: document.getElementById("next-page-btn"),
  pageIndicator: document.getElementById("page-indicator"),
  importBackHomeBtn: document.getElementById("import-back-home-btn"),
  importFileInput: document.getElementById("import-file-input"),
  importFileLabel: document.getElementById("import-file-label"),
  importUseAi: document.getElementById("import-use-ai"),
  importAnalyzeBtn: document.getElementById("import-analyze-btn"),
  importError: document.getElementById("import-error"),
  importSuccess: document.getElementById("import-success"),
  importSuccessText: document.getElementById("import-success-text"),
  importGotoBtn: document.getElementById("import-goto-btn"),
  importAnalysisPanel: document.getElementById("import-analysis-panel"),
  analysisFilenameTitle: document.getElementById("analysis-filename-title"),
  analysisMatchBadge: document.getElementById("analysis-match-badge"),
  importSheetSelect: document.getElementById("import-sheet-select"),
  importKpiGrid: document.getElementById("import-kpi-grid"),
  importAiCard: document.getElementById("import-ai-card"),
  importAiDomain: document.getElementById("import-ai-domain"),
  importAiElapsed: document.getElementById("import-ai-elapsed"),
  importReanalyzeAiBtn: document.getElementById("import-reanalyze-ai-btn"),
  importAiLoading: document.getElementById("import-ai-loading"),
  importAiError: document.getElementById("import-ai-error"),
  importAiSummary: document.getElementById("import-ai-summary"),
  importAiIndexes: document.getElementById("import-ai-indexes"),
  importProfileBody: document.getElementById("import-profile-body"),
  importPreviewHead: document.getElementById("import-preview-head"),
  importPreviewBody: document.getElementById("import-preview-body"),
  importTargetMode: document.getElementById("import-target-mode"),
  importDisplayNameGroup: document.getElementById("import-display-name-group"),
  importDisplayName: document.getElementById("import-display-name"),
  importDbModeGroup: document.getElementById("import-db-mode-group"),
  importDbMode: document.getElementById("import-db-mode"),
  importDbNameGroup: document.getElementById("import-db-name-group"),
  importDbName: document.getElementById("import-db-name"),
  importDedupeMode: document.getElementById("import-dedupe-mode"),
  importPrevDupWarn: document.getElementById("import-prev-dup-warn"),
  importDuplicatesPanel: document.getElementById("import-duplicates-panel"),
  importDuplicatesCount: document.getElementById("import-duplicates-count"),
  importDuplicatesBody: document.getElementById("import-duplicates-body"),
  batchPlanPanel: document.getElementById("batch-plan-panel"),
  batchPlanBadge: document.getElementById("batch-plan-badge"),
  batchGroupsContainer: document.getElementById("batch-groups-container"),
  batchCommitBtn: document.getElementById("batch-commit-btn"),
  batchCancelBtn: document.getElementById("batch-cancel-btn"),
  backupHistoryBody: document.getElementById("backup-history-body"),
  backupHistoryEmpty: document.getElementById("backup-history-empty"),
  importCommitBtn: document.getElementById("import-commit-btn"),
  importCancelBtn: document.getElementById("import-cancel-btn"),
  importedListBody: document.getElementById("imported-list-body"),
  importedEmpty: document.getElementById("imported-empty"),
  aiBackHomeBtn: document.getElementById("ai-back-home-btn"),
  aiStatusBanner: document.getElementById("ai-status-banner"),
  aiForm: document.getElementById("ai-form"),
  aiDatasetSelect: document.getElementById("ai-dataset-select"),
  aiModelSelect: document.getElementById("ai-model-select"),
  importAiModelSelect: document.getElementById("import-ai-model-select"),
  importAiModelChip: document.getElementById("import-ai-model-chip"),
  aiQuickButtons: document.querySelectorAll(".ai-quick-btn"),
  aiQuestionInput: document.getElementById("ai-question-input"),
  aiSubmitBtn: document.getElementById("ai-submit-btn"),
  aiClearBtn: document.getElementById("ai-clear-btn"),
  aiLoading: document.getElementById("ai-loading"),
  aiError: document.getElementById("ai-error"),
  aiResultCard: document.getElementById("ai-result-card"),
  aiResultDataset: document.getElementById("ai-result-dataset"),
  aiResultMeta: document.getElementById("ai-result-meta"),
  aiCopyAnswerBtn: document.getElementById("ai-copy-answer-btn"),
  aiResultQuestion: document.getElementById("ai-result-question"),
  aiAnswerBody: document.getElementById("ai-answer-body"),
  aiHistorySection: document.getElementById("ai-history-section"),
  aiHistoryList: document.getElementById("ai-history-list"),
  detailModal: document.getElementById("detail-modal"),
  modalTitle: document.getElementById("modal-title"),
  modalBody: document.getElementById("modal-body"),
  modalCloseBtn: document.getElementById("modal-close-btn"),
  modalDoneBtn: document.getElementById("modal-done-btn"),
};

function formatCurrency(val) {
  const num = Number(val);
  if (Number.isNaN(num)) return String(val ?? "");
  return "NT$ " + num.toLocaleString("zh-TW");
}

function formatNumber(val) {
  if (val === null || val === undefined || val === "") return "—";
  const num = Number(val);
  if (Number.isNaN(num)) return String(val);
  return num.toLocaleString("zh-TW");
}

function productStatusBadge(status) {
  if (status === "上架中") return "badge badge-success";
  if (status === "低庫存") return "badge badge-warning";
  return "badge badge-neutral";
}

function customerTierBadge(tier) {
  if (tier === "VIP") return "badge badge-vip";
  if (tier === "企業") return "badge badge-readonly";
  return "badge badge-neutral";
}

function showError(targetEl, message) {
  if (!message) {
    targetEl.textContent = "";
    targetEl.classList.add("hidden");
    return;
  }
  targetEl.textContent = message;
  targetEl.classList.remove("hidden");
}

async function apiFetch(url, options = {}) {
  const headers = {
    ...(options.headers || {}),
  };
  if (!(options.body instanceof ArrayBuffer) && !(options.body instanceof Uint8Array) && !(options.body instanceof File) && !headers["Content-Type"]) {
    headers["Content-Type"] = "application/json";
  }
  const res = await fetch(url, {
    credentials: "same-origin",
    ...options,
    headers,
  });
  let payload = {};
  try {
    payload = await res.json();
  } catch (_) {
    payload = {};
  }
  return { status: res.status, ok: res.ok, payload };
}

function isCustomDatasetKey(key) {
  return String(key || "").startsWith("custom:");
}

function getCustomDatasetId(key) {
  return Number(String(key).slice("custom:".length));
}

function getActiveDatasetMeta() {
  if (!isCustomDatasetKey(state.dataset)) {
    return BUILTIN_DATASETS[state.dataset];
  }
  const id = getCustomDatasetId(state.dataset);
  const found = state.customDatasets.find((d) => d.id === id);
  if (!found) return null;
  return {
    id: state.dataset,
    customId: found.id,
    label: found.display_name,
    endpoint: `/api/datasets/${found.id}`,
    searchPlaceholder: `搜尋「${found.display_name}」的所有欄位...`,
    columns: (found.columns || []).map((c) => ({
      key: c.key,
      label: c.label,
      sql_type: c.sql_type,
      className: c.sql_type === "INTEGER" || c.sql_type === "REAL" ? "num" : "",
      format: c.sql_type === "INTEGER" || c.sql_type === "REAL" ? formatNumber : null,
    })),
    detailFields: (found.columns || []).map((c) => ({
      key: c.key,
      label: c.label,
      format: c.sql_type === "INTEGER" || c.sql_type === "REAL" ? formatNumber : null,
    })),
  };
}

function showLoginView() {
  state.user = null;
  els.appView.classList.add("hidden");
  els.loginView.classList.remove("hidden");
  els.password.value = "";
  els.loginForm.classList.remove("hidden");
  els.registerForm.classList.add("hidden");
  els.signupToggle.classList.remove("hidden");
  showError(els.registerError, "");
  els.registerSuccess.classList.add("hidden");
  els.loginError.classList.remove("alert-warning");
  els.loginError.classList.add("alert-error");
  closeModal();
}

async function showAppView(user) {
  state.user = user;
  let roleLabel = "查詢員";
  let badgeText = "唯讀查詢模式";
  if (user.role === "admin") {
    roleLabel = "管理員";
    badgeText = "管理員模式";
  } else if (user.role === "importer") {
    roleLabel = "匯入員";
    badgeText = "資料匯入模式";
  }
  els.modeBadge.textContent = badgeText;
  els.userDisplay.textContent = `${user.display_name} (${user.username} · ${roleLabel})`;
  els.importNavBtn.classList.toggle("hidden", !user.can_import);
  els.usersNavBtn.classList.toggle("hidden", !user.is_admin);
  els.loginView.classList.add("hidden");
  els.appView.classList.remove("hidden");
  showError(els.loginError, "");

  await refreshCustomDatasets();
  showSearchView(true);
  if (user.is_admin) await refreshAdminPendingCount();
}

async function refreshCustomDatasets() {
  const { ok, payload } = await apiFetch("/api/datasets", { method: "GET" });
  if (ok && Array.isArray(payload.datasets)) {
    state.customDatasets = payload.datasets;
  } else {
    state.customDatasets = [];
  }
  if (isCustomDatasetKey(state.dataset)) {
    const id = getCustomDatasetId(state.dataset);
    if (!state.customDatasets.some((d) => d.id === id)) {
      state.dataset = "products";
    }
  }
  renderDatasetTabs();
  renderImportedListTable();
}

function renderDatasetTabs() {
  els.datasetTabs.replaceChildren();
  const tabDefs = [
    { key: "products", label: BUILTIN_DATASETS.products.label },
    { key: "customers", label: BUILTIN_DATASETS.customers.label },
    ...state.customDatasets.map((ds) => ({
      key: `custom:${ds.id}`,
      label: ds.display_name,
    })),
  ];

  tabDefs.forEach((tab) => {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "tab-btn" + (state.dataset === tab.key ? " active" : "");
    btn.dataset.dataset = tab.key;
    btn.textContent = tab.label;
    btn.addEventListener("click", () => {
      if (state.dataset === tab.key) return;
      state.dataset = tab.key;
      clearFilterState();
      syncSearchMetaUI();
      loadSearchMeta();
    });
    els.datasetTabs.appendChild(btn);
  });
}

function syncSearchMetaUI() {
  els.datasetTabs.querySelectorAll(".tab-btn").forEach((btn) => {
    btn.classList.toggle("active", btn.dataset.dataset === state.dataset);
  });
  const cfg = getActiveDatasetMeta();
  if (!cfg) return;
  els.searchPanelTitle.textContent = `條件查詢（${cfg.label}）`;
  els.searchInput.placeholder = cfg.searchPlaceholder;
}

function populateSelect(selectEl, allLabel, options, currentValue) {
  selectEl.replaceChildren();
  const defaultOpt = document.createElement("option");
  defaultOpt.value = "";
  defaultOpt.textContent = allLabel;
  selectEl.appendChild(defaultOpt);

  (options || []).forEach((optVal) => {
    const opt = document.createElement("option");
    opt.value = optVal;
    opt.textContent = optVal;
    selectEl.appendChild(opt);
  });

  selectEl.value = currentValue || "";
}

function renderKpis(cards, targetGrid = els.kpiGrid) {
  targetGrid.replaceChildren();
  (cards || []).forEach((card) => {
    const box = document.createElement("div");
    box.className = "kpi-card";

    const label = document.createElement("div");
    label.className = "kpi-label";
    label.textContent = card.label;

    const value = document.createElement("div");
    value.className = "kpi-value";
    value.textContent =
      typeof card.value === "number" ? card.value.toLocaleString("zh-TW") : String(card.value ?? "—");

    box.appendChild(label);
    box.appendChild(value);
    targetGrid.appendChild(box);
  });
}

function renderCriteriaChips() {
  const cfg = getActiveDatasetMeta();
  els.activeCriteria.replaceChildren();
  if (!cfg) return;

  const datasetChip = document.createElement("span");
  datasetChip.className = "criteria-chip criteria-chip-primary";
  datasetChip.textContent = `資料表：${cfg.label}`;
  els.activeCriteria.appendChild(datasetChip);

  const details = [];
  if (state.q) details.push(`關鍵字：${state.q}`);
  if (state.filter1) {
    const label1 = isCustomDatasetKey(state.dataset)
      ? (state.customFilters[0]?.label || "篩選一")
      : cfg.filter1Label;
    details.push(`${label1}：${state.filter1}`);
  }
  if (state.filter2) {
    const label2 = isCustomDatasetKey(state.dataset)
      ? (state.customFilters[1]?.label || "篩選二")
      : cfg.filter2Label;
    details.push(`${label2}：${state.filter2}`);
  }

  if (details.length === 0) {
    const allChip = document.createElement("span");
    allChip.className = "criteria-chip";
    allChip.textContent = "條件：全部資料";
    els.activeCriteria.appendChild(allChip);
  } else {
    details.forEach((text) => {
      const chip = document.createElement("span");
      chip.className = "criteria-chip";
      chip.textContent = text;
      els.activeCriteria.appendChild(chip);
    });
  }
}

function renderTableHead(columns) {
  els.tableHead.replaceChildren();
  const tr = document.createElement("tr");

  columns.forEach((col) => {
    const th = document.createElement("th");
    th.className = "sortable";
    if (col.className && col.className.includes("num")) {
      th.classList.add("num");
    }

    let arrow = "";
    if (state.sort === col.key) {
      arrow = state.order === "asc" ? " ▲" : " ▼";
    }
    th.textContent = col.label + arrow;
    th.addEventListener("click", () => {
      if (state.sort === col.key) {
        state.order = state.order === "asc" ? "desc" : "asc";
      } else {
        state.sort = col.key;
        state.order = "asc";
      }
      state.page = 1;
      loadResults();
    });
    tr.appendChild(th);
  });

  els.tableHead.appendChild(tr);
}

function renderTableBody(columns, detailFields, items) {
  els.tableBody.replaceChildren();

  if (!items || items.length === 0) {
    els.emptyState.classList.remove("hidden");
    return;
  }
  els.emptyState.classList.add("hidden");

  items.forEach((row) => {
    const tr = document.createElement("tr");
    tr.title = "點擊查看完整明細";
    tr.addEventListener("click", () => openModal(detailFields, row));

    columns.forEach((col) => {
      const td = document.createElement("td");
      if (col.className) {
        td.className = col.className;
      }
      const raw = row[col.key];
      if (col.badge) {
        const span = document.createElement("span");
        span.className = col.badge(raw);
        span.textContent = String(raw ?? "");
        td.appendChild(span);
      } else if (col.format) {
        td.textContent = col.format(raw);
      } else {
        td.textContent = raw === null || raw === undefined ? "" : String(raw);
      }
      tr.appendChild(td);
    });

    els.tableBody.appendChild(tr);
  });
}

function renderPagination(total, page, totalPages) {
  els.paginationInfo.textContent = `共 ${total} 筆資料`;
  els.pageIndicator.textContent = `第 ${page} / ${totalPages} 頁`;
  els.prevPageBtn.disabled = page <= 1;
  els.nextPageBtn.disabled = page >= totalPages;
}

function openModal(detailFields, row) {
  const cfg = getActiveDatasetMeta();
  els.modalTitle.textContent = `${cfg ? cfg.label : "資料"}明細（唯讀）`;
  els.modalBody.replaceChildren();

  detailFields.forEach((field) => {
    const dt = document.createElement("dt");
    dt.textContent = field.label;

    const dd = document.createElement("dd");
    const raw = row[field.key];
    dd.textContent = field.format
      ? field.format(raw)
      : (raw === null || raw === undefined || raw === "" ? "—" : String(raw));

    els.modalBody.appendChild(dt);
    els.modalBody.appendChild(dd);
  });

  els.detailModal.classList.remove("hidden");
}

function closeModal() {
  els.detailModal.classList.add("hidden");
}

function clearFilterState() {
  state.q = "";
  state.filter1 = "";
  state.filter2 = "";
  state.sort = "id";
  state.order = "asc";
  state.page = 1;
  els.searchInput.value = "";
  els.filter1.value = "";
  els.filter2.value = "";
}

function applyFilterMeta(payload) {
  const cfg = getActiveDatasetMeta();
  if (!cfg) return;

  if (!isCustomDatasetKey(state.dataset)) {
    els.filter1Group.classList.remove("hidden");
    els.filter2Group.classList.remove("hidden");
    els.filter1Label.textContent = cfg.filter1Label;
    els.filter2Label.textContent = cfg.filter2Label;

    const filters = payload.filters || {};
    const list1 = state.dataset === "products" ? filters.categories : filters.tiers;
    const list2 = state.dataset === "products" ? filters.statuses : filters.cities;
    populateSelect(els.filter1, cfg.filter1AllLabel, list1, state.filter1);
    populateSelect(els.filter2, cfg.filter2AllLabel, list2, state.filter2);
    renderKpis(cfg.kpis(payload.summary || {}));
    return;
  }

  const filterDefs = Array.isArray(payload.filters) ? payload.filters : [];
  state.customFilters = filterDefs;

  if (filterDefs[0]) {
    els.filter1Group.classList.remove("hidden");
    els.filter1Label.textContent = filterDefs[0].label;
    populateSelect(els.filter1, `全部${filterDefs[0].label}`, filterDefs[0].options, state.filter1);
  } else {
    els.filter1Group.classList.add("hidden");
    state.filter1 = "";
  }

  if (filterDefs[1]) {
    els.filter2Group.classList.remove("hidden");
    els.filter2Label.textContent = filterDefs[1].label;
    populateSelect(els.filter2, `全部${filterDefs[1].label}`, filterDefs[1].options, state.filter2);
  } else {
    els.filter2Group.classList.add("hidden");
    state.filter2 = "";
  }

  renderKpis(payload.summary || []);
}

async function loadSearchMeta() {
  const cfg = getActiveDatasetMeta();
  if (!cfg) return;
  showError(els.searchError, "");

  const { status, ok, payload } = await apiFetch(`${cfg.endpoint}?page=1&page_size=1`, {
    method: "GET",
  });

  if (status === 401) {
    showLoginView();
    return;
  }
  if (!ok) {
    showError(els.searchError, payload.error || "讀取資料摘要失敗");
    return;
  }

  applyFilterMeta(payload);
}

function showSearchView(resetInputs = false) {
  state.mode = "search";
  closeModal();
  if (resetInputs) {
    clearFilterState();
  } else {
    els.searchInput.value = state.q;
  }
  els.aiView.classList.add("hidden");
  els.usersView.classList.add("hidden");
  els.importView.classList.add("hidden");
  els.resultsView.classList.add("hidden");
  els.searchView.classList.remove("hidden");
  renderDatasetTabs();
  syncSearchMetaUI();
  loadSearchMeta();
}

function showResultsView() {
  state.q = els.searchInput.value.trim();
  state.filter1 = els.filter1Group.classList.contains("hidden") ? "" : els.filter1.value;
  state.filter2 = els.filter2Group.classList.contains("hidden") ? "" : els.filter2.value;
  state.page = 1;
  state.mode = "results";

  els.aiView.classList.add("hidden");
  els.usersView.classList.add("hidden");
  els.importView.classList.add("hidden");
  els.searchView.classList.add("hidden");
  els.resultsView.classList.remove("hidden");
  renderCriteriaChips();
  loadResults();
}

function showImportView() {
  if (!state.user || !state.user.can_import) return;
  state.mode = "import";
  closeModal();
  els.aiView.classList.add("hidden");
  els.usersView.classList.add("hidden");
  els.searchView.classList.add("hidden");
  els.resultsView.classList.add("hidden");
  els.importView.classList.remove("hidden");
  showError(els.importError, "");
  refreshCustomDatasets();
  refreshBackupHistory();
  loadAiStatus();
}

function populateAiDatasets() {
  const prev = els.aiDatasetSelect.value || state.dataset;
  els.aiDatasetSelect.replaceChildren();
  const options = [
    { key: "products", label: BUILTIN_DATASETS.products.label },
    { key: "customers", label: BUILTIN_DATASETS.customers.label },
    ...state.customDatasets.map((ds) => ({
      key: `custom:${ds.id}`,
      label: ds.display_name,
    })),
  ];
  options.forEach((optInfo) => {
    const opt = document.createElement("option");
    opt.value = optInfo.key;
    opt.textContent = optInfo.label;
    els.aiDatasetSelect.appendChild(opt);
  });
  if (options.some((o) => o.key === prev)) {
    els.aiDatasetSelect.value = prev;
  }
}

function populateModelSelects(status) {
  const selectedModel = status.account_model || (state.user && state.user.ai_model) || status.default_model || status.model || "";
  const selectedLabel = status.account_model_label || selectedModel;
  const models = selectedModel ? [{ id: selectedModel, label: selectedLabel }] : [];
  [els.aiModelSelect, els.importAiModelSelect].forEach((selectEl) => {
    selectEl.replaceChildren();
    models.forEach((m) => {
      const opt = document.createElement("option");
      opt.value = m.id;
      opt.textContent = m.label;
      selectEl.appendChild(opt);
    });
    selectEl.value = selectedModel;
    selectEl.disabled = true;
  });
}

async function loadAiStatus() {
  els.aiStatusBanner.className = "ai-status-banner";
  els.aiStatusBanner.textContent = "正在檢查本機 AGY 連線狀態...";
  const { status, ok, payload } = await apiFetch("/api/ai/status", { method: "GET" });
  if (status === 401) {
    showLoginView();
    return;
  }
  if (ok) {
    populateModelSelects(payload);
  }
  if (ok && payload.available) {
    els.aiStatusBanner.className = "ai-status-banner ready";
    const ver = payload.version ? `版本 ${payload.version}` : "";
    const modelLabel = payload.account_model_label || payload.account_model || "";
    const extra = [ver, modelLabel ? `帳號指定模型：${modelLabel}` : ""].filter(Boolean).join(" · ");
    els.aiStatusBanner.textContent = `本機 AGY CLI 已就緒${extra ? `（${extra}）` : ""} — 模型由管理員依帳號指定。`;
  } else {
    els.aiStatusBanner.className = "ai-status-banner unavailable";
    const model = ok ? `此帳號指定模型：${payload.account_model_label || payload.account_model}。` : "";
    els.aiStatusBanner.textContent = `${model}尚未偵測到本機 agy CLI，請確認已安裝於 ~/.local/bin/agy 後再使用。`;
  }
}

function addModelOptions(selectEl, models, selectedModel) {
  selectEl.replaceChildren();
  models.forEach((model) => {
    const option = document.createElement("option");
    option.value = model.id;
    option.textContent = model.label || model.id;
    selectEl.appendChild(option);
  });
  if (selectedModel && !models.some((model) => model.id === selectedModel)) {
    const option = document.createElement("option");
    option.value = selectedModel;
    option.textContent = selectedModel;
    selectEl.appendChild(option);
  }
  selectEl.value = selectedModel || (models[0] && models[0].id) || "";
}

function updateAdminPendingCount() {
  const count = state.adminUsers.filter((user) => user.account_status === "pending").length;
  els.usersNavCount.textContent = String(count);
  els.usersNavCount.classList.toggle("hidden", count === 0);
  els.adminPendingBanner.classList.toggle("hidden", count === 0);
  els.adminPendingBanner.textContent = count
    ? `有 ${count} 個帳號等待審核。確認申請後，按下「開通」即可讓使用者登入。`
    : "目前沒有待審核帳號。";
}

async function refreshAdminPendingCount() {
  const { ok, payload } = await apiFetch("/api/admin/users", { method: "GET" });
  if (ok) {
    state.adminUsers = payload.users || [];
    updateAdminPendingCount();
  }
}

function renderAdminUsers() {
  const roleLabels = { viewer: "查詢員", importer: "匯入員", admin: "管理員" };
  els.adminUsersBody.replaceChildren();
  els.adminUsersEmpty.classList.toggle("hidden", state.adminUsers.length > 0);
  updateAdminPendingCount();
  state.adminUsers.forEach((user) => {
    const row = document.createElement("tr");
    [user.username, user.display_name, roleLabels[user.role] || user.role].forEach((value) => {
      const cell = document.createElement("td");
      cell.textContent = value;
      row.appendChild(cell);
    });
    const statusCell = document.createElement("td");
    statusCell.className = "account-status-cell";
    const statusBadge = document.createElement("span");
    const isPending = user.account_status === "pending";
    statusBadge.className = `badge ${isPending ? "badge-warning" : "badge-success"}`;
    statusBadge.textContent = isPending ? "待審核" : "已開通";
    statusCell.appendChild(statusBadge);
    row.appendChild(statusCell);

    const modelCell = document.createElement("td");
    const modelSelect = document.createElement("select");
    modelSelect.className = "admin-model-select";
    modelSelect.setAttribute("aria-label", `${user.username} 使用的模型`);
    addModelOptions(modelSelect, state.adminModels, user.ai_model);
    modelSelect.addEventListener("change", async () => {
      modelSelect.disabled = true;
      const { ok, payload } = await apiFetch(`/api/admin/users/${user.id}/model`, {
        method: "POST",
        body: JSON.stringify({ ai_model: modelSelect.value }),
      });
      if (!ok) {
        els.adminUserMessage.textContent = payload.error || "更新帳號模型失敗";
        modelSelect.value = user.ai_model;
      } else {
        user.ai_model = modelSelect.value;
        els.adminUserMessage.textContent = `已更新 ${user.username} 的指定模型。`;
      }
      modelSelect.disabled = false;
    });
    modelCell.appendChild(modelSelect);
    row.appendChild(modelCell);

    const actionCell = document.createElement("td");
    actionCell.className = "account-action-cell";
    if (isPending) {
      const approveBtn = document.createElement("button");
      approveBtn.type = "button";
      approveBtn.className = "btn btn-primary btn-sm";
      approveBtn.textContent = "開通";
      approveBtn.setAttribute("aria-label", `審核並開通 ${user.username}`);
      approveBtn.addEventListener("click", async () => {
        if (!window.confirm(`確認審核並開通「${user.username}」？`)) return;
        approveBtn.disabled = true;
        const { ok, payload } = await apiFetch(`/api/admin/users/${user.id}/approve`, {
          method: "POST",
          body: "{}",
        });
        if (!ok) {
          els.adminUserMessage.textContent = payload.error || "開通帳號失敗";
          approveBtn.disabled = false;
          return;
        }
        await showUsersView();
        els.adminUserMessage.textContent = `已開通 ${user.username}，使用者現在可以登入。`;
      });
      actionCell.appendChild(approveBtn);
    } else {
      actionCell.textContent = "—";
    }
    row.appendChild(actionCell);
    els.adminUsersBody.appendChild(row);
  });
}

async function showUsersView() {
  if (!state.user || !state.user.is_admin) return;
  state.mode = "users";
  closeModal();
  [els.searchView, els.resultsView, els.importView, els.aiView].forEach((view) => view.classList.add("hidden"));
  els.usersView.classList.remove("hidden");
  els.adminUserMessage.textContent = "";
  const [statusResult, usersResult] = await Promise.all([
    apiFetch("/api/ai/status", { method: "GET" }),
    apiFetch("/api/admin/users", { method: "GET" }),
  ]);
  if (statusResult.status === 401 || usersResult.status === 401) {
    showLoginView();
    return;
  }
  if (!usersResult.ok) {
    els.adminUserMessage.textContent = usersResult.payload.error || "讀取使用者帳號失敗";
    return;
  }
  state.adminModels = statusResult.ok && Array.isArray(statusResult.payload.models)
    ? statusResult.payload.models
    : [];
  addModelOptions(els.adminNewModel, state.adminModels, state.user.ai_model);
  state.adminUsers = usersResult.payload.users || [];
  renderAdminUsers();
}

function appendInlineMarkdown(parent, text) {
  const tokenRe = /\[([^\]]+)\]\((https?:\/\/[^\s)]+)\)|(\*\*[^*]+\*\*|__[^_]+__|`[^`]+`|\*[^*]+\*)/g;
  let cursor = 0;
  let match;
  while ((match = tokenRe.exec(text)) !== null) {
    if (match.index > cursor) parent.appendChild(document.createTextNode(text.slice(cursor, match.index)));
    if (match[1] && match[2]) {
      const link = document.createElement("a");
      link.href = match[2];
      link.target = "_blank";
      link.rel = "noopener noreferrer";
      link.textContent = match[1];
      parent.appendChild(link);
    } else {
      const token = match[3];
      const isStrong = token.startsWith("**") || token.startsWith("__");
      const node = document.createElement(isStrong ? "strong" : token.startsWith("`") ? "code" : "em");
      node.textContent = isStrong ? token.slice(2, -2) : token.slice(1, -1);
      parent.appendChild(node);
    }
    cursor = tokenRe.lastIndex;
  }
  if (cursor < text.length) parent.appendChild(document.createTextNode(text.slice(cursor)));
}

function splitMarkdownTableRow(line) {
  return line.trim().replace(/^\|/, "").replace(/\|$/, "").split("|").map((cell) => cell.trim());
}

function renderFormattedAnswer(text, target = els.aiAnswerBody) {
  target.replaceChildren();
  const lines = String(text || "").split(/\r?\n/);
  let list = null;
  let listTag = "";
  let paragraph = [];
  let hasContent = false;

  const flushList = () => {
    if (list) target.appendChild(list);
    list = null;
    listTag = "";
  };
  const flushParagraph = () => {
    if (!paragraph.length) return;
    const p = document.createElement("p");
    if (!hasContent) p.className = "ai-answer-lead";
    appendInlineMarkdown(p, paragraph.join(" "));
    target.appendChild(p);
    hasContent = true;
    paragraph = [];
  };
  const flushBlocks = () => {
    flushParagraph();
    flushList();
  };
  const isTableDivider = (line) => /^\s*\|?\s*:?-{3,}:?\s*(\|\s*:?-{3,}:?\s*)+\|?\s*$/.test(line);

  for (let i = 0; i < lines.length; i += 1) {
    const line = lines[i].trim();
    if (!line) {
      flushBlocks();
      continue;
    }
    if (line.startsWith("```")) {
      flushBlocks();
      const codeLines = [];
      i += 1;
      while (i < lines.length && !lines[i].trim().startsWith("```")) {
        codeLines.push(lines[i]);
        i += 1;
      }
      const pre = document.createElement("pre");
      const code = document.createElement("code");
      code.textContent = codeLines.join("\n");
      pre.appendChild(code);
      target.appendChild(pre);
      hasContent = true;
      continue;
    }
    if (line.includes("|") && i + 1 < lines.length && isTableDivider(lines[i + 1].trim())) {
      flushBlocks();
      const wrap = document.createElement("div");
      wrap.className = "ai-table-wrap";
      const table = document.createElement("table");
      table.className = "ai-markdown-table";
      const thead = document.createElement("thead");
      const headRow = document.createElement("tr");
      splitMarkdownTableRow(line).forEach((value) => {
        const th = document.createElement("th");
        appendInlineMarkdown(th, value);
        headRow.appendChild(th);
      });
      thead.appendChild(headRow);
      table.appendChild(thead);
      const tbody = document.createElement("tbody");
      i += 2;
      while (i < lines.length && lines[i].trim().includes("|")) {
        const row = document.createElement("tr");
        splitMarkdownTableRow(lines[i].trim()).forEach((value) => {
          const td = document.createElement("td");
          appendInlineMarkdown(td, value);
          row.appendChild(td);
        });
        tbody.appendChild(row);
        i += 1;
      }
      i -= 1;
      table.appendChild(tbody);
      wrap.appendChild(table);
      target.appendChild(wrap);
      hasContent = true;
      continue;
    }
    const heading = line.match(/^(#{1,4})\s+(.+)$/);
    if (heading) {
      flushBlocks();
      const element = document.createElement(`h${Math.min(heading[1].length + 1, 5)}`);
      appendInlineMarkdown(element, heading[2]);
      target.appendChild(element);
      hasContent = true;
      continue;
    }
    if (/^(?:---+|\*\*\*+)$/.test(line)) {
      flushBlocks();
      target.appendChild(document.createElement("hr"));
      hasContent = true;
      continue;
    }
    if (line.startsWith("> ")) {
      flushBlocks();
      const quote = document.createElement("blockquote");
      appendInlineMarkdown(quote, line.slice(2));
      target.appendChild(quote);
      hasContent = true;
      continue;
    }
    const bullet = line.match(/^(?:[-*•]|(\d+)[.)])\s+(.*)$/);
    if (bullet) {
      flushParagraph();
      const nextTag = bullet[1] ? "ol" : "ul";
      if (!list || listTag !== nextTag) {
        flushList();
        list = document.createElement(nextTag);
        listTag = nextTag;
      }
      const li = document.createElement("li");
      appendInlineMarkdown(li, bullet[2]);
      list.appendChild(li);
      hasContent = true;
      continue;
    }
    flushList();
    paragraph.push(line);
  }
  flushBlocks();
  if (!target.childElementCount) {
    const empty = document.createElement("p");
    empty.className = "ai-answer-empty";
    empty.textContent = "AI 沒有回傳文字內容。";
    target.appendChild(empty);
  }
}

function renderAiHistory() {
  els.aiHistoryList.replaceChildren();
  if (!state.aiHistory || state.aiHistory.length === 0) {
    els.aiHistorySection.classList.add("hidden");
    return;
  }
  els.aiHistorySection.classList.remove("hidden");

  state.aiHistory.forEach((entry) => {
    const card = document.createElement("div");
    card.className = "ai-history-item";

    const qEl = document.createElement("div");
    qEl.className = "ai-history-q";
    qEl.textContent = `Q：${entry.question}`;

    const metaEl = document.createElement("div");
    metaEl.className = "ai-history-meta";
    metaEl.textContent = `${entry.datasetLabel} · ${entry.rowCount} 筆 · ${(entry.elapsedMs / 1000).toFixed(1)} 秒${entry.modelLabel ? ` · ${entry.modelLabel}` : ""}`;

    const aEl = document.createElement("div");
    aEl.className = "ai-history-a";
    renderFormattedAnswer(entry.answer, aEl);

    card.appendChild(qEl);
    card.appendChild(metaEl);
    card.appendChild(aEl);
    els.aiHistoryList.appendChild(card);
  });
}

async function showAiView() {
  state.mode = "ai";
  closeModal();
  els.searchView.classList.add("hidden");
  els.resultsView.classList.add("hidden");
  els.importView.classList.add("hidden");
  els.usersView.classList.add("hidden");
  els.aiView.classList.remove("hidden");
  showError(els.aiError, "");
  await refreshCustomDatasets();
  populateAiDatasets();
  await loadAiStatus();
}

async function loadResults() {
  const cfg = getActiveDatasetMeta();
  if (!cfg) return;

  const params = new URLSearchParams();
  if (state.q) params.set("q", state.q);
  if (!isCustomDatasetKey(state.dataset)) {
    if (state.filter1) params.set(cfg.filter1Key, state.filter1);
    if (state.filter2) params.set(cfg.filter2Key, state.filter2);
  } else {
    if (state.filter1 && state.customFilters[0]) {
      params.set("filter1_col", state.customFilters[0].key);
      params.set("filter1_val", state.filter1);
    }
    if (state.filter2 && state.customFilters[1]) {
      params.set("filter2_col", state.customFilters[1].key);
      params.set("filter2_val", state.filter2);
    }
  }
  params.set("sort", state.sort);
  params.set("order", state.order);
  params.set("page", String(state.page));
  params.set("page_size", String(state.pageSize));

  showError(els.tableError, "");
  const { status, ok, payload } = await apiFetch(`${cfg.endpoint}?${params.toString()}`, {
    method: "GET",
  });

  if (status === 401) {
    showLoginView();
    return;
  }
  if (!ok) {
    showError(els.tableError, payload.error || "查詢資料時發生錯誤");
    return;
  }

  state.page = payload.page || 1;
  state.totalPages = payload.total_pages || 1;
  state.items = payload.items || [];

  let columns = cfg.columns;
  let detailFields = cfg.detailFields;
  if (isCustomDatasetKey(state.dataset) && payload.dataset && Array.isArray(payload.dataset.columns)) {
    columns = payload.dataset.columns.map((c) => ({
      key: c.key,
      label: c.label,
      className: c.sql_type === "INTEGER" || c.sql_type === "REAL" ? "num" : "",
      format: c.sql_type === "INTEGER" || c.sql_type === "REAL" ? formatNumber : null,
    }));
    detailFields = payload.dataset.columns.map((c) => ({
      key: c.key,
      label: c.label,
      format: c.sql_type === "INTEGER" || c.sql_type === "REAL" ? formatNumber : null,
    }));
  }

  renderCriteriaChips();
  renderTableHead(columns);
  renderTableBody(columns, detailFields, state.items);
  renderPagination(payload.total || 0, state.page, state.totalPages);
}

/* Excel Import Workflow */
function formatProfileSummary(col) {
  if (col.sql_type === "INTEGER" || col.sql_type === "REAL") {
    const parts = [];
    if (col.min_value !== null && col.min_value !== undefined) {
      parts.push(`最小 ${formatNumber(col.min_value)}`);
    }
    if (col.max_value !== null && col.max_value !== undefined) {
      parts.push(`最大 ${formatNumber(col.max_value)}`);
    }
    if (col.avg_value !== null && col.avg_value !== undefined) {
      parts.push(`平均 ${formatNumber(col.avg_value)}`);
    }
    return parts.join(" · ") || "—";
  }
  const samples = col.sample_values || [];
  return samples.length > 0 ? `範例：${samples.join("、")}` : "—";
}

function syncImportCommitFieldsVisibility() {
  const val = els.importTargetMode.value;
  const isNew = val === "new_table";
  const isSeparate = els.importDbMode.value === "separate_db";
  els.importDisplayNameGroup.classList.toggle("hidden", !isNew);
  els.importDbModeGroup.classList.toggle("hidden", !isNew);
  els.importDbNameGroup.classList.toggle("hidden", !isNew || !isSeparate);
}

function populateTargetModeSelect(selectEl, matchingExisting, includeBuiltins) {
  const prev = selectEl.value;
  selectEl.replaceChildren();

  const optNew = document.createElement("option");
  optNew.value = "new_table";
  optNew.textContent = "建立新的自訂資料表";
  selectEl.appendChild(optNew);

  (matchingExisting || []).forEach((ds) => {
    const opt = document.createElement("option");
    opt.value = `append_custom:${ds.id}`;
    const dbHint = ds.db_file ? `databases/${ds.db_file}` : "data.db";
    opt.textContent = `追加寫入同格式既有表「${ds.display_name}」（${dbHint}）`;
    selectEl.appendChild(opt);
  });

  if (includeBuiltins) {
    const optProd = document.createElement("option");
    optProd.value = "append_products";
    optProd.textContent = "匯入／更新至「商品庫存」";
    selectEl.appendChild(optProd);

    const optCust = document.createElement("option");
    optCust.value = "append_customers";
    optCust.textContent = "匯入／更新至「客戶資料」";
    selectEl.appendChild(optCust);
  }

  const hasPrev = prev && Array.from(selectEl.options).some((o) => o.value === prev);
  selectEl.value = hasPrev ? prev : "new_table";
}

function renderDuplicatesTable(duplicates) {
  const list = Array.isArray(duplicates) ? duplicates : [];
  els.importDuplicatesBody.replaceChildren();
  if (list.length === 0) {
    els.importDuplicatesPanel.classList.add("hidden");
    return;
  }
  els.importDuplicatesCount.textContent = `共略過 ${list.length} 筆重複資料`;
  list.forEach((d) => {
    const tr = document.createElement("tr");

    const tdFile = document.createElement("td");
    tdFile.textContent = d.source_filename || "—";
    tr.appendChild(tdFile);

    const tdSheet = document.createElement("td");
    tdSheet.textContent = d.sheet_name || "—";
    tr.appendChild(tdSheet);

    const tdRow = document.createElement("td");
    tdRow.className = "num";
    tdRow.textContent = formatNumber(d.row_number);
    tr.appendChild(tdRow);

    const tdReason = document.createElement("td");
    const badge = document.createElement("span");
    badge.className = "badge badge-warning";
    badge.textContent = d.reason || "重複資料";
    tdReason.appendChild(badge);
    tr.appendChild(tdReason);

    const tdPreview = document.createElement("td");
    tdPreview.className = "mono";
    tdPreview.textContent = d.preview || "";
    tr.appendChild(tdPreview);

    els.importDuplicatesBody.appendChild(tr);
  });
  els.importDuplicatesPanel.classList.remove("hidden");
}

async function refreshBackupHistory() {
  const { ok, payload } = await apiFetch("/api/backups", { method: "GET" });
  const list = ok && Array.isArray(payload.backups) ? payload.backups : [];
  els.backupHistoryBody.replaceChildren();
  if (list.length === 0) {
    els.backupHistoryEmpty.classList.remove("hidden");
    return;
  }
  els.backupHistoryEmpty.classList.add("hidden");

  list.forEach((rec) => {
    const tr = document.createElement("tr");

    const tdAt = document.createElement("td");
    tdAt.className = "mono";
    tdAt.textContent = rec.created_at || "";
    tr.appendChild(tdAt);

    const tdFile = document.createElement("td");
    tdFile.textContent = rec.source_filename || "";
    tr.appendChild(tdFile);

    const tdTarget = document.createElement("td");
    const dbPart = rec.db_file ? `databases/${rec.db_file}` : "data.db";
    tdTarget.textContent = `${rec.target_display_name || "—"}（${dbPart}）`;
    tr.appendChild(tdTarget);

    const tdCounts = document.createElement("td");
    tdCounts.className = "num";
    const skipPart = rec.skipped_duplicates > 0 ? ` / 略過 ${rec.skipped_duplicates}` : "";
    const updPart = rec.updated_rows > 0 ? ` / 更新 ${rec.updated_rows}` : "";
    tdCounts.textContent = `新增 ${rec.inserted_rows}${updPart}${skipPart}`;
    tr.appendChild(tdCounts);

    const tdLinks = document.createElement("td");
    const wrap = document.createElement("div");
    wrap.className = "row-actions";
    if (rec.raw_backup_exists && rec.raw_backup_path) {
      const aRaw = document.createElement("a");
      aRaw.className = "btn btn-secondary btn-sm";
      aRaw.href = `/api/backups/download?path=${encodeURIComponent(rec.raw_backup_path)}`;
      aRaw.textContent = "下載原始檔";
      wrap.appendChild(aRaw);
    }
    if (rec.db_backup_exists && rec.db_backup_path) {
      const aDb = document.createElement("a");
      aDb.className = "btn btn-secondary btn-sm";
      aDb.href = `/api/backups/download?path=${encodeURIComponent(rec.db_backup_path)}`;
      aDb.textContent = "下載 .db 快照";
      wrap.appendChild(aDb);
    }
    if (wrap.childElementCount === 0) {
      tdLinks.textContent = "—";
    } else {
      tdLinks.appendChild(wrap);
    }
    tr.appendChild(tdLinks);

    els.backupHistoryBody.appendChild(tr);
  });
}

function renderImportAiCard(aiResult, isLoading = false, errorMsg = "") {
  const showCard = isLoading || Boolean(errorMsg) || Boolean(aiResult);
  els.importAiCard.classList.toggle("hidden", !showCard);
  if (!showCard) return;

  els.importAiLoading.classList.toggle("hidden", !isLoading);
  els.importReanalyzeAiBtn.disabled = isLoading;
  showError(els.importAiError, errorMsg);

  if (!aiResult) {
    els.importAiDomain.classList.add("hidden");
    els.importAiElapsed.classList.add("hidden");
    els.importAiModelChip.classList.add("hidden");
    els.importAiSummary.classList.add("hidden");
    els.importAiIndexes.classList.add("hidden");
    return;
  }

  if (aiResult.domain_category) {
    els.importAiDomain.textContent = `領域：${aiResult.domain_category}`;
    els.importAiDomain.classList.remove("hidden");
  } else {
    els.importAiDomain.classList.add("hidden");
  }

  if (aiResult.elapsed_ms) {
    els.importAiElapsed.textContent = `AI 耗時 ${(aiResult.elapsed_ms / 1000).toFixed(1)} 秒`;
    els.importAiElapsed.classList.remove("hidden");
  } else {
    els.importAiElapsed.classList.add("hidden");
  }

  if (aiResult.model_label || aiResult.model) {
    els.importAiModelChip.textContent = `模型：${aiResult.model_label || aiResult.model}`;
    els.importAiModelChip.classList.remove("hidden");
  } else {
    els.importAiModelChip.classList.add("hidden");
  }

  if (aiResult.summary) {
    els.importAiSummary.textContent = aiResult.summary;
    els.importAiSummary.classList.remove("hidden");
  } else {
    els.importAiSummary.classList.add("hidden");
  }

  els.importAiIndexes.replaceChildren();
  const sheet = state.importAnalysis && state.importAnalysis.sheets[state.importSelectedSheetIdx];
  const labelMap = {};
  if (sheet && Array.isArray(sheet.columns)) {
    sheet.columns.forEach((c) => {
      labelMap[c.key] = c.label;
    });
  }
  const idxKeys = Array.isArray(aiResult.recommended_indexes) ? aiResult.recommended_indexes : [];
  if (idxKeys.length > 0) {
    const titleChip = document.createElement("span");
    titleChip.className = "criteria-chip";
    titleChip.textContent = `建議索引：${idxKeys.map((k) => labelMap[k] || k).join("、")}`;
    els.importAiIndexes.appendChild(titleChip);
    els.importAiIndexes.classList.remove("hidden");
  } else {
    els.importAiIndexes.classList.add("hidden");
  }
}

function renderImportAnalysisSheet() {
  const analysis = state.importAnalysis;
  if (!analysis || !analysis.sheets || analysis.sheets.length === 0) {
    els.importAnalysisPanel.classList.add("hidden");
    return;
  }

  const sheet = analysis.sheets[state.importSelectedSheetIdx] || analysis.sheets[0];
  const aiColsByKey = {};
  if (state.importAiResult && Array.isArray(state.importAiResult.columns)) {
    state.importAiResult.columns.forEach((c) => {
      aiColsByKey[c.key] = c;
    });
  }

  state.importColumnTypes = {};
  sheet.columns.forEach((c) => {
    const aiCol = aiColsByKey[c.key];
    state.importColumnTypes[c.key] = (aiCol && aiCol.recommended_type) || c.sql_type;
  });

  els.analysisFilenameTitle.textContent = `分析結果：${analysis.filename}`;
  if (sheet.matched_builtin === "products") {
    els.analysisMatchBadge.textContent = "偵測到相符欄位：商品庫存";
    els.analysisMatchBadge.classList.remove("hidden");
  } else if (sheet.matched_builtin === "customers") {
    els.analysisMatchBadge.textContent = "偵測到相符欄位：客戶資料";
    els.analysisMatchBadge.classList.remove("hidden");
  } else {
    els.analysisMatchBadge.classList.add("hidden");
  }

  renderKpis(
    [
      { label: "資料筆數", value: sheet.row_count },
      { label: "偵測欄位數", value: sheet.col_count },
      { label: "工作表數", value: analysis.sheets.length },
    ],
    els.importKpiGrid
  );

  els.importProfileBody.replaceChildren();
  sheet.columns.forEach((col) => {
    const tr = document.createElement("tr");

    const tdLabel = document.createElement("td");
    tdLabel.textContent = col.label;
    tr.appendChild(tdLabel);

    const tdType = document.createElement("td");
    const select = document.createElement("select");
    select.className = "type-select";
    [
      { val: "TEXT", text: "文字 (TEXT)" },
      { val: "INTEGER", text: "整數 (INTEGER)" },
      { val: "REAL", text: "小數 (REAL)" },
    ].forEach((optInfo) => {
      const opt = document.createElement("option");
      opt.value = optInfo.val;
      opt.textContent = optInfo.text;
      select.appendChild(opt);
    });
    select.value = state.importColumnTypes[col.key] || col.sql_type;
    select.addEventListener("change", () => {
      state.importColumnTypes[col.key] = select.value;
    });
    tdType.appendChild(select);
    tr.appendChild(tdType);

    const tdNonEmpty = document.createElement("td");
    tdNonEmpty.className = "num";
    tdNonEmpty.textContent = formatNumber(col.non_empty);
    tr.appendChild(tdNonEmpty);

    const tdMissing = document.createElement("td");
    tdMissing.className = "num";
    tdMissing.textContent = formatNumber(col.missing);
    tr.appendChild(tdMissing);

    const tdUnique = document.createElement("td");
    tdUnique.className = "num";
    tdUnique.textContent = formatNumber(col.unique_count);
    tr.appendChild(tdUnique);

    const tdSummary = document.createElement("td");
    tdSummary.textContent = formatProfileSummary(col);
    tr.appendChild(tdSummary);

    const tdAiNote = document.createElement("td");
    const aiCol = aiColsByKey[col.key];
    if (aiCol && (aiCol.description || aiCol.warning)) {
      if (aiCol.description) {
        const descDiv = document.createElement("div");
        descDiv.className = "ai-col-note";
        descDiv.textContent = aiCol.description;
        tdAiNote.appendChild(descDiv);
      }
      if (aiCol.warning) {
        const warnDiv = document.createElement("div");
        warnDiv.className = "ai-col-warn";
        warnDiv.textContent = `⚠ ${aiCol.warning}`;
        tdAiNote.appendChild(warnDiv);
      }
    } else {
      tdAiNote.className = "ai-col-note";
      tdAiNote.textContent = "—";
    }
    tr.appendChild(tdAiNote);

    els.importProfileBody.appendChild(tr);
  });

  els.importPreviewHead.replaceChildren();
  const headTr = document.createElement("tr");
  sheet.columns.forEach((col) => {
    const th = document.createElement("th");
    th.textContent = col.label;
    headTr.appendChild(th);
  });
  els.importPreviewHead.appendChild(headTr);

  els.importPreviewBody.replaceChildren();
  (sheet.preview_rows || []).forEach((row) => {
    const tr = document.createElement("tr");
    sheet.columns.forEach((col) => {
      const td = document.createElement("td");
      if (col.sql_type === "INTEGER" || col.sql_type === "REAL") {
        td.className = "num";
      }
      td.textContent = row[col.key] ?? "";
      tr.appendChild(td);
    });
    els.importPreviewBody.appendChild(tr);
  });

  els.importDisplayName.value =
    (state.importAiResult && state.importAiResult.suggested_display_name) ||
    sheet.suggested_display_name ||
    "";
  els.importDbName.value =
    (state.importAiResult && state.importAiResult.suggested_db_name) ||
    sheet.suggested_db_name ||
    "";
  populateTargetModeSelect(els.importTargetMode, sheet.matching_existing_datasets || [], true);
  els.importDbMode.value = "separate_db";
  els.importDedupeMode.value = "skip";

  const warnings = [];
  const prevList = analysis.previously_imported || [];
  if (prevList.length > 0) {
    const lastPrev = prevList[0];
    warnings.push(
      `此檔案內容與先前匯入的「${lastPrev.source_filename}」（${lastPrev.created_at}，目標：${lastPrev.target_display_name}）完全相同；若為追加匯入，重複資料將自動略過。`
    );
  }
  if (sheet.in_file_duplicates > 0) {
    warnings.push(
      `偵測到檔內有 ${sheet.in_file_duplicates} 筆完全重複的資料列，預設將於寫入時自動略過並顯示明細。`
    );
  }
  if (warnings.length > 0) {
    els.importPrevDupWarn.textContent = `⚠ ${warnings.join(" ")}`;
    els.importPrevDupWarn.classList.remove("hidden");
  } else {
    els.importPrevDupWarn.textContent = "";
    els.importPrevDupWarn.classList.add("hidden");
  }

  syncImportCommitFieldsVisibility();
  els.importAnalysisPanel.classList.remove("hidden");
}

function renderBatchPlanPanel() {
  const plan = state.batchPlan;
  if (!plan || !Array.isArray(plan.groups) || plan.groups.length === 0) {
    els.batchPlanPanel.classList.add("hidden");
    return;
  }

  const totalFiles = plan.groups.reduce((acc, g) => acc + g.files.length, 0);
  els.batchPlanBadge.textContent = `共 ${totalFiles} 個檔案 · 自動分為 ${plan.groups.length} 組格式`;
  els.batchGroupsContainer.replaceChildren();

  plan.groups.forEach((group, idx) => {
    if (!state.batchGroupDrafts[group.group_id]) {
      state.batchGroupDrafts[group.group_id] = {
        targetMode: "new_table",
        displayName: group.suggested_display_name || "",
        dbMode: "separate_db",
        dbName: group.suggested_db_name || "",
        dedupeMode: "skip",
        aiSummary: "",
        columnDescriptions: {},
        recommendedIndexes: [],
        columnTypes: Object.fromEntries((group.columns || []).map((c) => [c.key, c.sql_type])),
      };
    }
    const draft = state.batchGroupDrafts[group.group_id];

    const card = document.createElement("div");
    card.className = "batch-group-card";

    const header = document.createElement("div");
    header.className = "batch-group-header";

    const chips = document.createElement("div");
    chips.className = "criteria-chips";

    const gChip = document.createElement("span");
    gChip.className = "criteria-chip criteria-chip-primary";
    gChip.textContent = `群組 ${idx + 1}（${group.files.length} 檔合併）`;
    chips.appendChild(gChip);

    const rowChip = document.createElement("span");
    rowChip.className = "criteria-chip";
    rowChip.textContent = `原始 ${group.total_rows} 筆 → 預計寫入 ${group.unique_rows} 筆`;
    chips.appendChild(rowChip);

    if (group.duplicate_rows > 0) {
      const dupChip = document.createElement("span");
      dupChip.className = "badge badge-warning";
      dupChip.textContent = `將略過 ${group.duplicate_rows} 筆重複資料`;
      chips.appendChild(dupChip);
    }

    const aiBtn = document.createElement("button");
    aiBtn.type = "button";
    aiBtn.className = "btn btn-secondary btn-sm";
    aiBtn.textContent = "以 Gemini AI 建議命名與摘要";
    aiBtn.addEventListener("click", async () => {
      const firstFile = group.files[0];
      if (!firstFile) return;
      aiBtn.disabled = true;
      aiBtn.textContent = "AI 分析中...";
      try {
        const { ok, payload } = await apiFetch("/api/import/ai-analyze", {
          method: "POST",
          body: JSON.stringify({
            upload_id: firstFile.upload_id,
            sheet_name: firstFile.sheet_name,
            model: els.importAiModelSelect.value || "",
          }),
        });
        if (!ok || !payload.ai) {
          showError(els.importError, payload.error || "AI 建議失敗");
          return;
        }
        const ai = payload.ai;
        draft.displayName = ai.suggested_display_name || draft.displayName;
        draft.dbName = ai.suggested_db_name || draft.dbName;
        draft.aiSummary = ai.summary || "";
        draft.recommendedIndexes = ai.recommended_indexes || [];
        draft.columnDescriptions = {};
        (ai.columns || []).forEach((c) => {
          if (c.description) draft.columnDescriptions[c.key] = c.description;
          if (c.recommended_type) draft.columnTypes[c.key] = c.recommended_type;
        });
        renderBatchPlanPanel();
      } finally {
        aiBtn.disabled = false;
      }
    });

    header.appendChild(chips);
    header.appendChild(aiBtn);
    card.appendChild(header);

    const filesList = document.createElement("div");
    filesList.className = "batch-files-list";
    group.files.forEach((f) => {
      const pill = document.createElement("span");
      pill.className = "batch-file-pill";
      pill.textContent = `${f.filename}（${f.sheet_name} · ${f.row_count} 筆）`;
      if (f.previously_imported && f.previously_imported.length > 0) {
        const warn = document.createElement("span");
        warn.className = "badge badge-warning";
        warn.textContent = "曾匯入過";
        pill.appendChild(warn);
      }
      filesList.appendChild(pill);
    });
    card.appendChild(filesList);

    if (draft.aiSummary) {
      const sumP = document.createElement("p");
      sumP.className = "import-ai-summary";
      sumP.textContent = `AI 摘要：${draft.aiSummary}`;
      card.appendChild(sumP);
    }

    if (group.duplicate_samples && group.duplicate_samples.length > 0) {
      const dupBox = document.createElement("div");
      dupBox.className = "batch-dup-box";
      const dupTitle = document.createElement("strong");
      dupTitle.textContent = `預覽偵測到的重複列（共 ${group.duplicate_rows} 筆，預設將自動略過）：`;
      dupBox.appendChild(dupTitle);
      const ul = document.createElement("ul");
      group.duplicate_samples.slice(0, 5).forEach((d) => {
        const li = document.createElement("li");
        li.textContent = `${d.source_filename} 第 ${d.row_number} 列（${d.reason}）：${d.preview}`;
        ul.appendChild(li);
      });
      dupBox.appendChild(ul);
      card.appendChild(dupBox);
    }

    const fieldsGrid = document.createElement("div");
    fieldsGrid.className = "commit-fields";

    const gTarget = document.createElement("div");
    gTarget.className = "form-group";
    const lTarget = document.createElement("label");
    lTarget.textContent = "寫入方式";
    const sTarget = document.createElement("select");
    populateTargetModeSelect(sTarget, group.matching_existing_datasets || [], false);
    sTarget.value = draft.targetMode;
    gTarget.appendChild(lTarget);
    gTarget.appendChild(sTarget);
    fieldsGrid.appendChild(gTarget);

    const gDisplay = document.createElement("div");
    gDisplay.className = "form-group";
    const lDisplay = document.createElement("label");
    lDisplay.textContent = "資料表顯示名稱";
    const iDisplay = document.createElement("input");
    iDisplay.type = "text";
    iDisplay.value = draft.displayName;
    iDisplay.addEventListener("input", () => {
      draft.displayName = iDisplay.value;
    });
    gDisplay.appendChild(lDisplay);
    gDisplay.appendChild(iDisplay);
    fieldsGrid.appendChild(gDisplay);

    const gDbMode = document.createElement("div");
    gDbMode.className = "form-group";
    const lDbMode = document.createElement("label");
    lDbMode.textContent = "資料庫儲存方式";
    const sDbMode = document.createElement("select");
    [
      { val: "separate_db", text: "合併建立單一獨立資料庫（databases/*.db）" },
      { val: "main_db", text: "存入主資料庫（data.db）" },
    ].forEach((o) => {
      const opt = document.createElement("option");
      opt.value = o.val;
      opt.textContent = o.text;
      sDbMode.appendChild(opt);
    });
    sDbMode.value = draft.dbMode;
    gDbMode.appendChild(lDbMode);
    gDbMode.appendChild(sDbMode);
    fieldsGrid.appendChild(gDbMode);

    const gDbName = document.createElement("div");
    gDbName.className = "form-group";
    const lDbName = document.createElement("label");
    lDbName.textContent = "獨立資料庫檔名（自動加上 .db）";
    const iDbName = document.createElement("input");
    iDbName.type = "text";
    iDbName.value = draft.dbName;
    iDbName.addEventListener("input", () => {
      draft.dbName = iDbName.value;
    });
    gDbName.appendChild(lDbName);
    gDbName.appendChild(iDbName);
    fieldsGrid.appendChild(gDbName);

    const gDedupe = document.createElement("div");
    gDedupe.className = "form-group";
    const lDedupe = document.createElement("label");
    lDedupe.textContent = "重複資料處理方式";
    const sDedupe = document.createElement("select");
    [
      { val: "skip", text: "自動略過重複資料（並顯示明細）" },
      { val: "keep_all", text: "全部保留不去重" },
    ].forEach((o) => {
      const opt = document.createElement("option");
      opt.value = o.val;
      opt.textContent = o.text;
      sDedupe.appendChild(opt);
    });
    sDedupe.value = draft.dedupeMode;
    sDedupe.addEventListener("change", () => {
      draft.dedupeMode = sDedupe.value;
    });
    gDedupe.appendChild(lDedupe);
    gDedupe.appendChild(sDedupe);
    fieldsGrid.appendChild(gDedupe);

    const syncCardFields = () => {
      const isNew = draft.targetMode === "new_table";
      const isSep = draft.dbMode === "separate_db";
      gDisplay.classList.toggle("hidden", !isNew);
      gDbMode.classList.toggle("hidden", !isNew);
      gDbName.classList.toggle("hidden", !isNew || !isSep);
    };
    sTarget.addEventListener("change", () => {
      draft.targetMode = sTarget.value;
      syncCardFields();
    });
    sDbMode.addEventListener("change", () => {
      draft.dbMode = sDbMode.value;
      syncCardFields();
    });
    syncCardFields();

    card.appendChild(fieldsGrid);
    els.batchGroupsContainer.appendChild(card);
  });

  els.batchPlanPanel.classList.remove("hidden");
}

async function runImportAiAnalysis() {
  if (!state.importAnalysis) return;
  const sheet =
    state.importAnalysis.sheets[state.importSelectedSheetIdx] ||
    state.importAnalysis.sheets[0];
  if (!sheet) return;

  state.importAiResult = null;
  renderImportAiCard(null, true, "");

  const { status, ok, payload } = await apiFetch("/api/import/ai-analyze", {
    method: "POST",
    body: JSON.stringify({
      upload_id: state.importAnalysis.upload_id,
      sheet_name: sheet.sheet_name,
      model: els.importAiModelSelect.value || "",
    }),
  });
  if (status === 401) {
    showLoginView();
    return;
  }
  if (!ok || !payload.ai) {
    renderImportAiCard(null, false, payload.error || "AGY AI 分析失敗，您仍可手動確認型別後存入。");
    return;
  }

  state.importAiResult = payload.ai;
  renderImportAiCard(state.importAiResult, false, "");
  renderImportAnalysisSheet();
}

function renderImportedListTable() {
  els.importedListBody.replaceChildren();
  if (!state.customDatasets || state.customDatasets.length === 0) {
    els.importedEmpty.classList.remove("hidden");
    return;
  }
  els.importedEmpty.classList.add("hidden");

  state.customDatasets.forEach((ds) => {
    const tr = document.createElement("tr");

    const tdName = document.createElement("td");
    tdName.textContent = ds.display_name;
    tr.appendChild(tdName);

    const tdDbFile = document.createElement("td");
    tdDbFile.className = "mono";
    tdDbFile.textContent = ds.db_file ? `databases/${ds.db_file}` : "data.db";
    tr.appendChild(tdDbFile);

    const tdFile = document.createElement("td");
    tdFile.textContent = ds.source_filename;
    tr.appendChild(tdFile);

    const tdSheet = document.createElement("td");
    tdSheet.textContent = ds.sheet_name || "—";
    tr.appendChild(tdSheet);

    const tdCount = document.createElement("td");
    tdCount.className = "num";
    tdCount.textContent = formatNumber(ds.row_count);
    tr.appendChild(tdCount);

    const tdBy = document.createElement("td");
    tdBy.textContent = ds.imported_by;
    tr.appendChild(tdBy);

    const tdAt = document.createElement("td");
    tdAt.className = "mono";
    tdAt.textContent = ds.created_at;
    tr.appendChild(tdAt);

    const tdActions = document.createElement("td");
    const actionWrap = document.createElement("div");
    actionWrap.className = "row-actions";

    const queryBtn = document.createElement("button");
    queryBtn.type = "button";
    queryBtn.className = "btn btn-secondary btn-sm";
    queryBtn.textContent = "前往查詢";
    queryBtn.addEventListener("click", () => {
      state.dataset = `custom:${ds.id}`;
      showSearchView(true);
    });

    const deleteBtn = document.createElement("button");
    deleteBtn.type = "button";
    deleteBtn.className = "btn btn-danger btn-sm";
    deleteBtn.textContent = "刪除";
    deleteBtn.addEventListener("click", async () => {
      const { ok, payload } = await apiFetch(`/api/datasets/${ds.id}`, {
        method: "DELETE",
        body: "{}",
      });
      if (!ok) {
        showError(els.importError, payload.error || "刪除資料表失敗");
        return;
      }
      await refreshCustomDatasets();
    });

    actionWrap.appendChild(queryBtn);
    actionWrap.appendChild(deleteBtn);
    tdActions.appendChild(actionWrap);
    tr.appendChild(tdActions);

    els.importedListBody.appendChild(tr);
  });
}

function resetImportForm() {
  state.importAnalysis = null;
  state.importSelectedSheetIdx = 0;
  state.importColumnTypes = {};
  state.importAiResult = null;
  state.batchPlan = null;
  state.batchGroupDrafts = {};
  els.importFileInput.value = "";
  els.importFileLabel.textContent = "尚未選擇檔案";
  els.importAnalysisPanel.classList.add("hidden");
  els.batchPlanPanel.classList.add("hidden");
  els.importPrevDupWarn.classList.add("hidden");
  renderImportAiCard(null, false, "");
}

async function initAuth() {
  const { ok, payload } = await apiFetch("/api/me", { method: "GET" });
  if (ok && payload.authenticated && payload.user) {
    await showAppView(payload.user);
  } else {
    showLoginView();
  }
}

els.loginForm.addEventListener("submit", async (e) => {
  e.preventDefault();
  showError(els.loginError, "");
  const username = els.username.value.trim();
  const password = els.password.value;
  if (!username || !password) {
    showError(els.loginError, "請輸入帳號與密碼");
    return;
  }

  els.loginSubmit.disabled = true;
  try {
    const { ok, payload } = await apiFetch("/api/login", {
      method: "POST",
      body: JSON.stringify({ username, password }),
    });
    if (!ok || !payload.user) {
      if (payload.code === "ACCOUNT_PENDING") {
        els.loginError.classList.remove("alert-error");
        els.loginError.classList.add("alert-warning");
      } else {
        els.loginError.classList.remove("alert-warning");
        els.loginError.classList.add("alert-error");
      }
      showError(els.loginError, payload.error || "登入失敗，請檢查帳號密碼");
      return;
    }
    await showAppView(payload.user);
  } finally {
    els.loginSubmit.disabled = false;
  }
});

els.signupToggle.addEventListener("click", () => {
  showError(els.registerError, "");
  els.registerSuccess.classList.add("hidden");
  els.loginForm.classList.add("hidden");
  els.signupToggle.classList.add("hidden");
  els.registerForm.classList.remove("hidden");
  els.registerUsername.focus();
});

document.getElementById("register-cancel").addEventListener("click", () => {
  els.registerForm.classList.add("hidden");
  els.loginForm.classList.remove("hidden");
  els.signupToggle.classList.remove("hidden");
});

els.registerForm.addEventListener("submit", async (e) => {
  e.preventDefault();
  showError(els.registerError, "");
  els.registerSuccess.classList.add("hidden");
  els.registerSubmit.disabled = true;
  try {
    const { ok, payload } = await apiFetch("/api/register", {
      method: "POST",
      body: JSON.stringify({
        username: els.registerUsername.value.trim(),
        display_name: els.registerDisplayName.value.trim(),
        password: els.registerPassword.value,
      }),
    });
    if (!ok) {
      showError(els.registerError, payload.error || "建立帳號失敗");
      return;
    }
    els.registerPassword.value = "";
    els.registerSuccess.textContent = "申請已送出，等待管理員審核開通。通過後即可使用此帳號登入。";
    els.registerSuccess.classList.remove("hidden");
  } finally {
    els.registerSubmit.disabled = false;
  }
});

els.adminCreateUserForm.addEventListener("submit", async (e) => {
  e.preventDefault();
  els.adminUserMessage.textContent = "";
  els.adminCreateUserSubmit.disabled = true;
  try {
    const { ok, payload } = await apiFetch("/api/admin/users", {
      method: "POST",
      body: JSON.stringify({
        username: els.adminNewUsername.value.trim(),
        display_name: els.adminNewDisplayName.value.trim(),
        password: els.adminNewPassword.value,
        role: els.adminNewRole.value,
        ai_model: els.adminNewModel.value,
      }),
    });
    if (!ok) {
      els.adminUserMessage.textContent = payload.error || "建立帳號失敗";
      return;
    }
    els.adminCreateUserForm.reset();
    await showUsersView();
    els.adminUserMessage.textContent = "帳號已建立並立即開通。";
  } finally {
    els.adminCreateUserSubmit.disabled = false;
  }
});

els.logoutBtn.addEventListener("click", async () => {
  await apiFetch("/api/logout", { method: "POST", body: "{}" });
  showLoginView();
});

els.homeBrandBtn.addEventListener("click", () => {
  showSearchView(false);
});

els.homeBtn.addEventListener("click", () => {
  showSearchView(false);
});

els.importNavBtn.addEventListener("click", () => {
  showImportView();
});

els.aiNavBtn.addEventListener("click", () => {
  showAiView();
});

els.usersNavBtn.addEventListener("click", () => {
  showUsersView();
});

els.usersBackHomeBtn.addEventListener("click", () => {
  showSearchView(false);
});

els.aiBackHomeBtn.addEventListener("click", () => {
  showSearchView(false);
});

els.aiQuickButtons.forEach((btn) => {
  btn.addEventListener("click", () => {
    els.aiQuestionInput.value = btn.dataset.prompt || "";
    els.aiQuestionInput.focus();
  });
});

els.aiClearBtn.addEventListener("click", () => {
  els.aiQuestionInput.value = "";
  showError(els.aiError, "");
});

els.aiCopyAnswerBtn.addEventListener("click", async () => {
  if (!state.latestAiAnswer) return;
  const originalText = els.aiCopyAnswerBtn.textContent;
  try {
    await navigator.clipboard.writeText(state.latestAiAnswer);
    els.aiCopyAnswerBtn.textContent = "已複製";
    window.setTimeout(() => { els.aiCopyAnswerBtn.textContent = originalText; }, 1400);
  } catch (_) {
    showError(els.aiError, "無法存取剪貼簿，請手動選取回答文字複製");
  }
});

els.aiForm.addEventListener("submit", async (e) => {
  e.preventDefault();
  showError(els.aiError, "");
  const dataset = els.aiDatasetSelect.value;
  const question = els.aiQuestionInput.value.trim();
  if (!question) {
    showError(els.aiError, "請輸入想要詢問 AI 的分析問題");
    return;
  }

  els.aiSubmitBtn.disabled = true;
  els.aiLoading.classList.remove("hidden");
  try {
    const { status, ok, payload } = await apiFetch("/api/ai/ask", {
      method: "POST",
      body: JSON.stringify({ dataset, question, model: els.aiModelSelect.value || "" }),
    });
    if (status === 401) {
      showLoginView();
      return;
    }
    if (!ok) {
      showError(els.aiError, payload.error || "AGY 分析失敗");
      return;
    }

    els.aiResultDataset.textContent = `資料表：${payload.dataset_label || dataset}`;
    els.aiResultMeta.textContent = `取樣 ${payload.sampled_rows ?? 0} / ${payload.row_count ?? 0} 筆 · ${((payload.elapsed_ms || 0) / 1000).toFixed(1)} 秒 · ${payload.model_label || payload.model || "預設模型"}`;
    els.aiResultQuestion.textContent = question;
    state.latestAiAnswer = payload.answer || "";
    renderFormattedAnswer(state.latestAiAnswer);
    els.aiResultCard.classList.remove("hidden");

    state.aiHistory.unshift({
      question,
      datasetLabel: payload.dataset_label || dataset,
      modelLabel: payload.model_label || payload.model || "",
      rowCount: payload.row_count ?? 0,
      elapsedMs: payload.elapsed_ms || 0,
      answer: payload.answer || "",
    });
    renderAiHistory();
  } finally {
    els.aiSubmitBtn.disabled = false;
    els.aiLoading.classList.add("hidden");
  }
});

els.importBackHomeBtn.addEventListener("click", () => {
  showSearchView(false);
});

els.searchForm.addEventListener("submit", (e) => {
  e.preventDefault();
  showResultsView();
});

els.viewAllBtn.addEventListener("click", () => {
  clearFilterState();
  showResultsView();
});

els.clearFormBtn.addEventListener("click", () => {
  clearFilterState();
});

els.backToSearchBtn.addEventListener("click", () => {
  showSearchView(false);
});

els.emptyBackBtn.addEventListener("click", () => {
  showSearchView(false);
});

els.resetToSearchBtn.addEventListener("click", () => {
  showSearchView(true);
});

els.prevPageBtn.addEventListener("click", () => {
  if (state.page > 1) {
    state.page -= 1;
    loadResults();
  }
});

els.nextPageBtn.addEventListener("click", () => {
  if (state.page < state.totalPages) {
    state.page += 1;
    loadResults();
  }
});

els.importFileInput.addEventListener("change", () => {
  const files = els.importFileInput.files ? Array.from(els.importFileInput.files) : [];
  if (files.length === 0) {
    els.importFileLabel.textContent = "尚未選擇檔案";
  } else if (files.length === 1) {
    els.importFileLabel.textContent = `已選擇：${files[0].name} (${(files[0].size / 1024).toFixed(1)} KB)`;
  } else {
    const names = files.map((f) => f.name).join("、");
    els.importFileLabel.textContent = `已選擇 ${files.length} 個檔案（批次模式）：${names}`;
  }
  showError(els.importError, "");
  els.importSuccess.classList.add("hidden");
  els.importDuplicatesPanel.classList.add("hidden");
});

els.importAnalyzeBtn.addEventListener("click", async () => {
  showError(els.importError, "");
  els.importSuccess.classList.add("hidden");
  els.importDuplicatesPanel.classList.add("hidden");

  const files = els.importFileInput.files ? Array.from(els.importFileInput.files) : [];
  if (files.length === 0) {
    showError(els.importError, "請先選擇要上傳的 .xlsx 或 .csv 檔案");
    return;
  }

  els.importAnalyzeBtn.disabled = true;
  try {
    if (files.length === 1) {
      els.batchPlanPanel.classList.add("hidden");
      const file = files[0];
      const buffer = await file.arrayBuffer();
      const { status, ok, payload } = await apiFetch("/api/import/analyze", {
        method: "POST",
        headers: {
          "Content-Type": "application/octet-stream",
          "X-Filename": encodeURIComponent(file.name),
        },
        body: buffer,
      });
      if (status === 401) {
        showLoginView();
        return;
      }
      if (!ok) {
        showError(els.importError, payload.error || "檔案分析失敗");
        return;
      }

      state.importAnalysis = payload;
      state.importSelectedSheetIdx = 0;
      state.importAiResult = null;

      els.importSheetSelect.replaceChildren();
      (payload.sheets || []).forEach((s, idx) => {
        const opt = document.createElement("option");
        opt.value = String(idx);
        opt.textContent = `${s.sheet_name} (${s.row_count} 筆)`;
        els.importSheetSelect.appendChild(opt);
      });

      renderImportAiCard(null, false, "");
      renderImportAnalysisSheet();
      if (els.importUseAi.checked) {
        await runImportAiAnalysis();
      }
      return;
    }

    // Batch mode (2+ files)
    els.importAnalysisPanel.classList.add("hidden");
    const uploadedItems = [];
    for (const file of files) {
      const buffer = await file.arrayBuffer();
      const { status, ok, payload } = await apiFetch("/api/import/analyze", {
        method: "POST",
        headers: {
          "Content-Type": "application/octet-stream",
          "X-Filename": encodeURIComponent(file.name),
        },
        body: buffer,
      });
      if (status === 401) {
        showLoginView();
        return;
      }
      if (!ok) {
        showError(els.importError, `檔案「${file.name}」分析失敗：${payload.error || "格式錯誤"}`);
        return;
      }
      const firstSheet = (payload.sheets || [])[0];
      uploadedItems.push({
        upload_id: payload.upload_id,
        sheet_name: firstSheet ? firstSheet.sheet_name : "",
      });
    }

    const { status: pStatus, ok: pOk, payload: planPayload } = await apiFetch("/api/import/batch-plan", {
      method: "POST",
      body: JSON.stringify({ items: uploadedItems }),
    });
    if (pStatus === 401) {
      showLoginView();
      return;
    }
    if (!pOk) {
      showError(els.importError, planPayload.error || "建立批次匯入規劃失敗");
      return;
    }

    state.batchPlan = planPayload;
    state.batchGroupDrafts = {};
    renderBatchPlanPanel();
  } finally {
    els.importAnalyzeBtn.disabled = false;
  }
});

els.importUseAi.addEventListener("change", () => {
  els.importAiModelSelect.disabled = true;
});

els.importReanalyzeAiBtn.addEventListener("click", async () => {
  await runImportAiAnalysis();
});

els.importSheetSelect.addEventListener("change", async () => {
  state.importSelectedSheetIdx = Number(els.importSheetSelect.value) || 0;
  state.importAiResult = null;
  renderImportAiCard(null, false, "");
  renderImportAnalysisSheet();
  if (els.importUseAi.checked) {
    await runImportAiAnalysis();
  }
});

els.importTargetMode.addEventListener("change", () => {
  syncImportCommitFieldsVisibility();
});

els.importDbMode.addEventListener("change", () => {
  syncImportCommitFieldsVisibility();
});

els.importCancelBtn.addEventListener("click", () => {
  resetImportForm();
});

els.importCommitBtn.addEventListener("click", async () => {
  if (!state.importAnalysis) return;
  showError(els.importError, "");
  const sheet = state.importAnalysis.sheets[state.importSelectedSheetIdx] || state.importAnalysis.sheets[0];
  const rawTarget = els.importTargetMode.value;
  let targetMode = rawTarget;
  let targetDatasetId = null;
  if (rawTarget.startsWith("append_custom:")) {
    targetMode = "append_custom";
    targetDatasetId = Number(rawTarget.slice("append_custom:".length));
  }
  const displayName = els.importDisplayName.value.trim();
  const dbMode = els.importDbMode.value;
  const dbName = els.importDbName.value.trim();
  const dedupeMode = els.importDedupeMode.value;

  const colDescriptions = {};
  if (state.importAiResult && Array.isArray(state.importAiResult.columns)) {
    state.importAiResult.columns.forEach((c) => {
      if (c.description) {
        colDescriptions[c.key] = c.description;
      }
    });
  }
  const recommendedIndexes =
    (state.importAiResult && Array.isArray(state.importAiResult.recommended_indexes))
      ? state.importAiResult.recommended_indexes
      : [];
  const aiSummary = (state.importAiResult && state.importAiResult.summary) || "";

  els.importCommitBtn.disabled = true;
  try {
    const { status, ok, payload } = await apiFetch("/api/import/commit", {
      method: "POST",
      body: JSON.stringify({
        upload_id: state.importAnalysis.upload_id,
        sheet_name: sheet.sheet_name,
        target_mode: targetMode,
        target_dataset_id: targetDatasetId,
        display_name: displayName,
        db_mode: dbMode,
        db_name: dbName,
        dedupe_mode: dedupeMode,
        ai_summary: aiSummary,
        column_descriptions: colDescriptions,
        recommended_indexes: recommendedIndexes,
        column_types: state.importColumnTypes,
      }),
    });
    if (status === 401) {
      showLoginView();
      return;
    }
    if (!ok) {
      showError(els.importError, payload.error || "寫入 SQLite 資料庫失敗");
      return;
    }

    const inserted = payload.inserted_rows ?? payload.row_count ?? 0;
    const skipped = payload.skipped_duplicates ?? 0;
    const updated = payload.updated_rows ?? 0;
    const skipNote = skipped > 0 ? `，已自動略過 ${skipped} 筆重複資料` : "";
    const updNote = updated > 0 ? `，更新 ${updated} 筆` : "";

    if (payload.target_mode === "new_table") {
      state.lastCommittedDatasetKey = `custom:${payload.dataset_id}`;
      const dbTargetLabel = payload.db_rel_path || "data.db";
      els.importSuccessText.textContent = `匯入完成！已自動建立資料庫「${dbTargetLabel}」，新增 ${inserted} 筆資料至「${payload.display_name}」${skipNote}（已自動備份原始檔與 .db）。`;
    } else if (payload.target_mode === "append_custom") {
      state.lastCommittedDatasetKey = `custom:${payload.dataset_id}`;
      const dbTargetLabel = payload.db_rel_path || "data.db";
      els.importSuccessText.textContent = `追加匯入完成！已在「${dbTargetLabel}」的「${payload.display_name}」新增 ${inserted} 筆${skipNote}（目前共 ${payload.total_rows_after ?? inserted} 筆，已自動備份）。`;
    } else if (payload.target_mode === "append_products") {
      state.lastCommittedDatasetKey = "products";
      els.importSuccessText.textContent = `匯入完成！商品庫存新增 ${inserted} 筆${updNote}${skipNote}（已自動備份）。`;
    } else if (payload.target_mode === "append_customers") {
      state.lastCommittedDatasetKey = "customers";
      els.importSuccessText.textContent = `匯入完成！客戶資料新增 ${inserted} 筆${updNote}${skipNote}（已自動備份）。`;
    }

    els.importSuccess.classList.remove("hidden");
    renderDuplicatesTable(payload.duplicates || []);
    resetImportForm();
    await refreshCustomDatasets();
    await refreshBackupHistory();
  } finally {
    els.importCommitBtn.disabled = false;
  }
});

els.batchCancelBtn.addEventListener("click", () => {
  resetImportForm();
});

els.batchCommitBtn.addEventListener("click", async () => {
  if (!state.batchPlan || !Array.isArray(state.batchPlan.groups)) return;
  showError(els.importError, "");

  const groupSpecs = state.batchPlan.groups.map((g) => {
    const draft = state.batchGroupDrafts[g.group_id] || {};
    const rawTarget = draft.targetMode || "new_table";
    let targetMode = rawTarget;
    let targetDatasetId = null;
    if (rawTarget.startsWith("append_custom:")) {
      targetMode = "append_custom";
      targetDatasetId = Number(rawTarget.slice("append_custom:".length));
    }
    return {
      items: g.files.map((f) => ({ upload_id: f.upload_id, sheet_name: f.sheet_name })),
      target_mode: targetMode,
      target_dataset_id: targetDatasetId,
      display_name: (draft.displayName || "").trim(),
      db_mode: draft.dbMode || "separate_db",
      db_name: (draft.dbName || "").trim(),
      dedupe_mode: draft.dedupeMode || "skip",
      ai_summary: draft.aiSummary || "",
      column_descriptions: draft.columnDescriptions || {},
      recommended_indexes: draft.recommendedIndexes || [],
      column_types: draft.columnTypes || {},
    };
  });

  els.batchCommitBtn.disabled = true;
  try {
    const { status, ok, payload } = await apiFetch("/api/import/batch-commit", {
      method: "POST",
      body: JSON.stringify({ groups: groupSpecs }),
    });
    if (status === 401) {
      showLoginView();
      return;
    }
    if (!ok) {
      showError(els.importError, payload.error || "批次寫入 SQLite 失敗");
      return;
    }

    const firstGroup = (payload.groups || [])[0];
    if (firstGroup && firstGroup.dataset_id) {
      state.lastCommittedDatasetKey = `custom:${firstGroup.dataset_id}`;
    }
    const dbNames = (payload.groups || []).map((g) => g.db_rel_path || g.display_name).join("、");
    const skipNote = payload.total_skipped_duplicates > 0
      ? `，自動略過 ${payload.total_skipped_duplicates} 筆重複資料`
      : "";
    els.importSuccessText.textContent = `批次匯入完成！共處理 ${payload.total_files} 個檔案，寫入「${dbNames}」共 ${payload.total_inserted} 筆${skipNote}（已自動備份原始檔與 .db）。`;
    els.importSuccess.classList.remove("hidden");
    renderDuplicatesTable(payload.duplicates || []);
    resetImportForm();
    await refreshCustomDatasets();
    await refreshBackupHistory();
  } finally {
    els.batchCommitBtn.disabled = false;
  }
});

els.importGotoBtn.addEventListener("click", () => {
  if (state.lastCommittedDatasetKey) {
    state.dataset = state.lastCommittedDatasetKey;
  }
  showSearchView(true);
});

els.modalCloseBtn.addEventListener("click", closeModal);
els.modalDoneBtn.addEventListener("click", closeModal);
els.detailModal.addEventListener("click", (e) => {
  if (e.target === els.detailModal) {
    closeModal();
  }
});
document.addEventListener("keydown", (e) => {
  if (e.key === "Escape" && !els.detailModal.classList.contains("hidden")) {
    closeModal();
  }
});

initAuth();
