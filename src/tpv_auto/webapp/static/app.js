const fmtInt = (n) => Number(n || 0).toLocaleString("en-US");
const fmtBytes = (bytes) => {
  const b = Number(bytes || 0);
  if (b < 1024) return `${b} B`;
  if (b < 1024 * 1024) return `${(b / 1024).toFixed(1)} KB`;
  return `${(b / (1024 * 1024)).toFixed(2)} MB`;
};
const localTodayIso = () => {
  const d = new Date();
  const yr = d.getFullYear();
  const mo = String(d.getMonth() + 1).padStart(2, "0");
  const da = String(d.getDate()).padStart(2, "0");
  return `${yr}-${mo}-${da}`;
};
const esc = (val) =>
  String(val ?? "")
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#39;");

const state = {
  catalogItems: [],
  poLedger: null,
  poViewMode: "open",
  editingPoKey: null,
  poBusy: false,
  reconcileReport: null,
  reconcileFilter: "ISSUE",
  warehouseDetail: null,
  scheduleDetail: null,
  scheduleDates: [],
  currentPdfUrl: null,
  currentJobId: null,
  activeTaskMode: "declaration",
  recentJobs: [],
  lctSourceMode: "job",
  lctSourceModeTouched: false,
  lctSelectedJobId: null,
  lctLastJobId: null,
  lctBusy: false,
  lctSourceLocal: null,
  lctTruckCount: 1,
  lctActiveTruckIndex: 0,
  lctTruckRows: [
    { truck_info: "", pallets: "" },
    { truck_info: "", pallets: "" },
  ],
  lctSourcePallets: null,
  lctInspectSeq: 0,
  nativeFileDialog: false,
  pickerBusy: false,
  warehouseLocal: null,
  scheduleLocal: null,
};

// Core DOM Elements
const form = document.getElementById("generator-form");
const fileWh = document.getElementById("file-warehouse");
const fileSc = document.getElementById("file-schedule");
const inputPoInitFile = document.getElementById("input-po-init-file");
const inputPoAppendFile = document.getElementById("input-po-append-file");
const inputDeliveryDate = document.getElementById("input-delivery-date");
const inputDocDate = document.getElementById("input-doc-date");
const btnPreview = document.getElementById("btn-preview");
const btnGenerate = document.getElementById("btn-generate");
const btnReset = document.getElementById("btn-reset-form");
const statusBox = document.getElementById("status-box");
const statusText = document.getElementById("status-text");
const progressEl = document.getElementById("work-progress");
const errorPanel = document.getElementById("error-panel");
const emptyState = document.getElementById("empty-state");
const summaryPanel = document.getElementById("summary-panel");
const downloadPanel = document.getElementById("download-panel");
const pdfViewerWrap = document.getElementById("pdf-viewer-wrap");
const pdfIframe = document.getElementById("pdf-iframe");
const btnTogglePdf = document.getElementById("btn-toggle-pdf");

// Task Mode Switcher & List Chung Tu / BBGN DOM Elements
const btnModeDeclaration = document.getElementById("btn-mode-declaration");
const btnModeListCt = document.getElementById("btn-mode-list-ct");
const taskPanelDeclaration = document.getElementById("task-panel-declaration");
const taskPanelListCt = document.getElementById("task-panel-list-ct");
const listCtForm = document.getElementById("list-ct-form");
const radioLctJob = document.getElementById("radio-lct-job");
const radioLctUpload = document.getElementById("radio-lct-upload");
const lctSourceJobWrap = document.getElementById("lct-source-job-wrap");
const lctSourceUploadWrap = document.getElementById("lct-source-upload-wrap");
const selectListCtJob = document.getElementById("select-list-ct-job");
const lctJobTruckNote = document.getElementById("lct-job-truck-note");
const lctNoJobsHint = document.getElementById("lct-no-jobs-hint");
const fileListCtSource = document.getElementById("file-list-ct-source");
const btnPickLctSource = document.getElementById("btn-pick-lct-source");
const btnClearLctSource = document.getElementById("btn-clear-lct-source");
const nameListCtSource = document.getElementById("name-list-ct-source");
const selectLctTruckCount = document.getElementById("select-lct-truck-count");
const btnLctAddTruck = document.getElementById("btn-lct-add-truck");
const lctSingleTruckWrap = document.getElementById("lct-single-truck-wrap");
const lctMultiTruckWrap = document.getElementById("lct-multi-truck-wrap");
const lctPalletSourceInfo = document.getElementById("lct-pallet-source-info");
const lctPalletCoverageBadge = document.getElementById("lct-pallet-coverage-badge");
const lctPalletChipsWrap = document.getElementById("lct-pallet-chips-wrap");
const lctActiveTruckChipHint = document.getElementById("lct-active-truck-chip-hint");
const lctPalletChipsGrid = document.getElementById("lct-pallet-chips-grid");
const lctMultiTruckRows = document.getElementById("lct-multi-truck-rows");
const inputTruckInfo = document.getElementById("input-truck-info");
const btnGenerateListCt = document.getElementById("btn-generate-list-ct");
const listCtStatusBox = document.getElementById("list-ct-status-box");
const listCtStatusText = document.getElementById("list-ct-status-text");
const listCtProgress = document.getElementById("list-ct-progress");
const listCtErrorBox = document.getElementById("list-ct-error-box");
const listCtResultBox = document.getElementById("list-ct-result-box");
const lctResultFilename = document.getElementById("lct-result-filename");
const lctResultMeta = document.getElementById("lct-result-meta");
const linkLctDownload = document.getElementById("link-lct-download");
const linkLctZip = document.getElementById("link-lct-zip");
const btnLctOpenFolder = document.getElementById("btn-lct-open-folder");
const btnGotoListCtCurrent = document.getElementById("btn-goto-list-ct-current");

const poLedgerDialog = document.getElementById("po-ledger-dialog");
const poConfirmInitDialog = document.getElementById("po-confirm-init-dialog");
const warehouseDialog = document.getElementById("warehouse-dialog");
const scheduleDialog = document.getElementById("schedule-dialog");
const catalogDialog = document.getElementById("catalog-dialog");
const updaterDialog = document.getElementById("updater-dialog");
const versionBadge = document.getElementById("version-badge");
const btnCheckUpdate = document.getElementById("btn-check-update");
const btnCheckUpdateLabel = document.getElementById("btn-check-update-label");
const updaterCurVer = document.getElementById("updater-cur-ver");
const updaterLatestVer = document.getElementById("updater-latest-ver");
const updaterStatusBox = document.getElementById("updater-status-box");
const updaterProgress = document.getElementById("updater-progress");
const updaterGuarantees = document.getElementById("updater-guarantees");
const btnConfirmUpdate = document.getElementById("btn-confirm-update");
const btnUpdaterCancel = document.getElementById("btn-updater-cancel");

// Fallback for <dialog closedby="any"> where browser lacks native closedBy
if (!("closedBy" in HTMLDialogElement.prototype)) {
  const outside = (e, dlg) => {
    const r = dlg.getBoundingClientRect();
    return e.clientX < r.left || e.clientX > r.right || e.clientY < r.top || e.clientY > r.bottom;
  };
  for (const dlg of document.querySelectorAll('dialog[closedby="any"]')) {
    let pressedOutside = false;
    dlg.addEventListener("pointerdown", (e) => {
      pressedOutside = outside(e, dlg);
    });
    dlg.addEventListener("pointerup", (e) => {
      if (pressedOutside && outside(e, dlg)) dlg.close();
    });
  }
}

function setBusy(busy, message = "") {
  btnPreview.disabled = busy;
  btnGenerate.disabled = busy;
  if (busy) {
    statusText.textContent = message;
    progressEl.removeAttribute("value");
    statusBox.hidden = false;
  } else {
    statusBox.hidden = true;
  }
}

function clearError() {
  errorPanel.hidden = true;
  document.getElementById("error-details").innerHTML = "";
}

function showPoFeedback(msg, isError = false) {
  const el = document.getElementById("po-action-feedback");
  el.textContent = msg;
  el.className = `feedback-banner ${isError ? "is-error" : "is-success"}`;
  el.hidden = false;
}

function hidePoFeedback() {
  document.getElementById("po-action-feedback").hidden = true;
}

function resetReconcileReport() {
  state.reconcileReport = null;
  document.getElementById("reconcile-results-box").hidden = true;
  document.getElementById("tbody-reconcile").innerHTML = "";
}

function askPoReplaceConfirmation(fileName) {
  return new Promise((resolve) => {
    document.getElementById("po-confirm-init-msg").textContent =
      `Bạn đang chọn tệp "${fileName}" cho mục Sổ gốc. Thao tác "Xác nhận thay Sổ gốc" sẽ thay thế sổ đang theo dõi hiện tại (vẫn có thể Hoàn tác). Nếu đây là file PO mới tinh hàng tuần cần nối tiếp vào lượng tồn đang có, hãy chọn "Dùng làm + Cộng dồn PO mới".`;
    poConfirmInitDialog.returnValue = "";
    const onClose = () => {
      const choice = poConfirmInitDialog.returnValue || "cancel";
      poConfirmInitDialog.returnValue = "";
      poConfirmInitDialog.removeEventListener("close", onClose);
      resolve(choice);
    };
    poConfirmInitDialog.addEventListener("close", onClose);
    poConfirmInitDialog.showModal();
  });
}

function showError(payload) {
  const titleEl = document.getElementById("error-title");
  const codeBadge = document.getElementById("error-code-badge");
  const msgEl = document.getElementById("error-message");
  const detailsEl = document.getElementById("error-details");

  const code = payload?.error_code || "ERROR";
  codeBadge.textContent = code;
  msgEl.textContent = payload?.message || "Đã xảy ra lỗi khi kiểm tra dữ liệu.";
  detailsEl.innerHTML = "";

  if (code === "LEDGER_NOT_INITIALIZED") {
    titleEl.textContent = "Chưa nạp Sổ Cái Tồn PO ban đầu (File 1)";
    detailsEl.innerHTML = `<button type="button" id="btn-err-init-po" class="btn btn-primary">Tải Sổ Tồn PO gốc lên ngay</button>`;
    document.getElementById("btn-err-init-po").addEventListener("click", () => triggerInitPoPicker());
  } else if (code === "QUANTITY_MISMATCH" && payload?.details?.diffs?.length) {
    titleEl.textContent = "Lệch số lượng giữa Lịch giao / Hàng xuất và Kho đóng gói";
    const rows = payload.details.diffs
      .map(
        (d) => `<tr>
          <td><strong>${esc(d.part_no)}</strong></td>
          <td class="num">${fmtInt(d.schedule_pcs)}</td>
          <td class="num">${fmtInt(d.warehouse_pcs)}</td>
          <td class="num"><strong>${d.diff_pcs > 0 ? "+" : ""}${fmtInt(d.diff_pcs)}</strong></td>
        </tr>`
      )
      .join("");
    detailsEl.innerHTML = `<div class="table-wrapper"><table>
      <thead><tr><th>Mã hàng lệch</th><th class="num">SL Lịch giao</th><th class="num">SL Kho đóng</th><th class="num">Chênh lệch (Kho - Lịch)</th></tr></thead>
      <tbody>${rows}</tbody></table></div>`;
  } else if (code === "INSUFFICIENT_PO_BALANCE" && payload?.details?.shortages?.length) {
    titleEl.textContent = "Thiếu số dư PO để mở tờ khai (Có thể bấm sửa tay tồn PO ngay bên dưới)";
    const rows = payload.details.shortages
      .map(
        (s) => `<tr>
          <td><strong>${esc(s.part_no)}</strong></td>
          <td class="num">${fmtInt(s.needed_pcs)}</td>
          <td class="num">${fmtInt(s.available_pcs)}</td>
          <td class="num"><strong>-${fmtInt(s.short_pcs)}</strong></td>
          <td>
            <button type="button" class="btn-xs btn-xs-primary btn-fix-short-po" data-part="${esc(s.part_no)}">
              Mở Sổ PO sửa tay mã ${esc(s.part_no)}
            </button>
          </td>
        </tr>`
      )
      .join("");
    detailsEl.innerHTML = `<div class="table-wrapper"><table>
      <thead><tr><th>Mã hàng</th><th class="num">Cần xuất (pcs)</th><th class="num">Tồn PO hiện có</th><th class="num">Thiếu (pcs)</th><th>Xử lý mở tờ khai sớm</th></tr></thead>
      <tbody>${rows}</tbody></table></div>`;
    detailsEl.querySelectorAll(".btn-fix-short-po").forEach((btn) => {
      btn.addEventListener("click", () => {
        openPoLedgerDialog({ filterPart: btn.dataset.part, viewMode: "all" });
      });
    });
  } else if (code === "UNKNOWN_PART" && payload?.details?.missing_parts?.length) {
    titleEl.textContent = "Phát hiện mã hàng mới chưa có trong Danh mục Tổng hợp";
    const btns = payload.details.missing_parts
      .map(
        (p) =>
          `<button type="button" class="btn btn-secondary btn-add-missing-part" data-part="${esc(p)}">+ Khai báo mã ${esc(p)}</button>`
      )
      .join(" ");
    detailsEl.innerHTML = `<div style="display:flex;gap:0.5rem;flex-wrap:wrap">${btns}</div>`;
    detailsEl.querySelectorAll(".btn-add-missing-part").forEach((b) => {
      b.addEventListener("click", () => openCatalogDialog(b.dataset.part));
    });
  } else if (code === "SCHEDULE_DATE_NOT_FOUND" && payload?.details?.available_dates?.length) {
    titleEl.textContent = "Ngày giao hàng đang chọn không khớp với các cột ngày trong Lịch giao";
    renderScheduleDatePills(payload.details.available_dates);
  } else if (code === "FILE_CHANGED_ON_DISK") {
    titleEl.textContent = "Tệp Excel vừa được chỉnh sửa & lưu lại sau khi chọn";
    if (typeof payload?.onReselect === "function") {
      const lbl = payload.fileName ? `Chọn lại tệp "${esc(payload.fileName)}" ngay` : "Chọn lại tệp ngay";
      detailsEl.innerHTML = `<button type="button" id="btn-err-reselect-file" class="btn btn-primary">${lbl}</button>`;
      document.getElementById("btn-err-reselect-file").addEventListener("click", () => payload.onReselect());
    }
  } else {
    titleEl.textContent = "Không thể xử lý hồ sơ đầu vào";
  }

  errorPanel.hidden = false;
  errorPanel.scrollIntoView({ behavior: "smooth", block: "nearest" });
}

// Accessible Main Workspace Tabs
const tabs = Array.from(document.querySelectorAll('[role="tab"]'));
const panels = Array.from(document.querySelectorAll('[role="tabpanel"]'));

function selectTab(targetTab, focusTab = false) {
  for (const t of tabs) {
    const isSel = t === targetTab;
    t.setAttribute("aria-selected", String(isSel));
    t.tabIndex = isSel ? 0 : -1;
  }
  for (const p of panels) {
    const match = p.id === targetTab.dataset.panel;
    p.hidden = !match;
    if (match) {
      p.tabIndex = 0;
    } else {
      p.removeAttribute("tabindex");
    }
  }
  if (focusTab) targetTab.focus();
}

tabs.forEach((tab, idx) => {
  tab.addEventListener("click", () => selectTab(tab, false));
  tab.addEventListener("keydown", (e) => {
    let nextIdx = null;
    if (e.key === "ArrowRight") nextIdx = (idx + 1) % tabs.length;
    else if (e.key === "ArrowLeft") nextIdx = (idx - 1 + tabs.length) % tabs.length;
    else if (e.key === "Home") nextIdx = 0;
    else if (e.key === "End") nextIdx = tabs.length - 1;
    if (nextIdx !== null) {
      e.preventDefault();
      selectTab(tabs[nextIdx], true);
    }
  });
});

panels.forEach((panel) => {
  panel.addEventListener("beforematch", () => {
    const owner = tabs.find((t) => t.dataset.panel === panel.id);
    if (owner) selectTab(owner, false);
  });
});

// ============================================================================
// FILE 1: Persistent Master PO Ledger (Inspect, Init, Append, Edit, Reconcile)
// ============================================================================
async function loadPoLedger() {
  try {
    const res = await fetch("/api/po-ledger");
    const data = await res.json();
    state.poLedger = data;
    renderPoSlotCard();
    renderPoLedgerModal();
  } catch {
    document.getElementById("badge-po-state").textContent = "Lỗi tải sổ";
  }
}

function renderPoSlotCard() {
  const slot = document.getElementById("slot-po");
  const badge = document.getElementById("badge-po-state");
  const summaryEl = document.getElementById("summary-po-ledger");
  const subEl = document.getElementById("sub-po-last-action");
  const btnInit = document.getElementById("btn-po-init");
  const btnModalInit = document.getElementById("btn-modal-po-init");

  const d = state.poLedger;
  if (!d || !d.initialized) {
    slot.classList.remove("has-file");
    badge.className = "pill pill-warning";
    badge.textContent = "Chưa nạp sổ gốc";
    summaryEl.textContent =
      "Bấm nút 'Tải file lên (Sổ gốc)' bên dưới để nạp bảng tồn PO tính đến hết hôm qua. Từ lần sau ứng dụng sẽ tự lưu trừ lùi.";
    subEl.textContent = "Chưa có dữ liệu tồn PO trong ứng dụng";
    btnInit.textContent = "Tải file lên (Sổ gốc)";
    btnModalInit.textContent = "Tải file lên (Sổ gốc)";
    return;
  }

  slot.classList.add("has-file");
  badge.className = "pill pill-success";
  badge.textContent = `${fmtInt(d.open_po_rows)} PO còn mở`;
  summaryEl.textContent = `Tổng tồn: ${fmtInt(d.total_remaining_pcs)} pcs (${d.distinct_parts} mã · ${fmtInt(d.total_po_rows)} dòng PO). Bấm vào ô này để mở xem chi tiết & sửa tay.`;
  subEl.textContent = d.last_action || `Nguồn: ${d.source_filename || "Sổ Tồn PO"}`;
  btnInit.textContent = "Tải sổ gốc mới";
  btnModalInit.textContent = "Tải sổ gốc mới";
}

function renderPoLedgerModal() {
  const d = state.poLedger;
  const undoBtn = document.getElementById("btn-modal-po-undo");
  const exportLink = document.getElementById("link-po-export");

  if (!d || !d.initialized) {
    undoBtn.disabled = true;
    exportLink.setAttribute("aria-disabled", "true");
    document.getElementById("po-kpi-open").textContent = "0";
    document.getElementById("po-kpi-total-rows").textContent = "Chưa khởi tạo Sổ Cái";
    document.getElementById("po-kpi-pcs").textContent = "0 pcs";
    document.getElementById("po-kpi-parts").textContent = "0 mã hàng";
    document.getElementById("po-kpi-dates-count").textContent = "0 ngày";
    document.getElementById("po-kpi-latest-date").textContent = "Chưa trừ ngày nào";
    document.getElementById("po-kpi-manual").textContent = "0 dòng";
    document.getElementById("po-kpi-source").textContent = "Chưa nạp file";
    document.getElementById("thead-po-ledger").innerHTML = "";
    document.getElementById("tbody-po-ledger").innerHTML =
      `<tr><td class="empty-cell">Chưa có Sổ Tồn PO. Hãy bấm nút <strong>Tải file lên (Sổ gốc)</strong> ở thanh công cụ phía trên để nạp bảng tồn PO ban đầu.</td></tr>`;
    return;
  }

  undoBtn.disabled = !d.can_undo || state.poBusy;
  exportLink.removeAttribute("aria-disabled");
  document.getElementById("po-kpi-open").textContent = `${fmtInt(d.open_po_rows)} PO`;
  document.getElementById("po-kpi-total-rows").textContent = `trên ${fmtInt(d.total_po_rows)} tổng PO lưu trữ`;
  document.getElementById("po-kpi-pcs").textContent = `${fmtInt(d.total_remaining_pcs)} pcs`;
  document.getElementById("po-kpi-parts").textContent = `${d.distinct_parts} mã hàng`;
  const dates = d.deducted_dates || [];
  document.getElementById("po-kpi-dates-count").textContent = `${dates.length} ngày`;
  document.getElementById("po-kpi-latest-date").textContent = dates.length
    ? `Gần nhất: ${dates[dates.length - 1]}`
    : "Chưa trừ ngày nào trên sổ này";
  document.getElementById("po-kpi-manual").textContent = `${d.manual_edit_count} dòng`;
  document.getElementById("po-kpi-source").textContent = d.source_filename || "Sổ Cái App";

  renderPoLedgerTableRows();
}

function renderPoLedgerTableRows() {
  const d = state.poLedger;
  if (!d || !d.initialized) return;

  const thead = document.getElementById("thead-po-ledger");
  const tbody = document.getElementById("tbody-po-ledger");
  const q = (document.getElementById("po-search-input").value || "").trim().toLowerCase();

  if (state.poViewMode === "by_part") {
    thead.innerHTML = `<tr>
      <th scope="col">Mã hàng (Part No)</th>
      <th scope="col">Tên hàng</th>
      <th scope="col" class="num">Số PO còn tồn</th>
      <th scope="col" class="num">Tổng PO lịch sử</th>
      <th scope="col" class="num">Tổng tồn khả dụng (pcs)</th>
      <th scope="col">Thao tác</th>
    </tr>`;

    const list = (d.by_part || []).filter(
      (p) => !q || p.part_no.toLowerCase().includes(q) || (p.part_name || "").toLowerCase().includes(q)
    );
    if (!list.length) {
      tbody.innerHTML = `<tr><td colspan="6" class="empty-cell">Không tìm thấy mã hàng phù hợp.</td></tr>`;
      return;
    }
    tbody.innerHTML = list
      .map(
        (p) => `<tr>
          <td><strong>${esc(p.part_no)}</strong></td>
          <td>${esc(p.part_name || "—")}</td>
          <td class="num">${fmtInt(p.open_po_count)}</td>
          <td class="num">${fmtInt(p.total_po_count)}</td>
          <td class="num"><strong>${fmtInt(p.remaining_pcs)}</strong></td>
          <td>
            <button type="button" class="btn-xs btn-drill-part" data-part="${esc(p.part_no)}">
              Xem &amp; Sửa từng PO
            </button>
          </td>
        </tr>`
      )
      .join("");
    tbody.querySelectorAll(".btn-drill-part").forEach((btn) => {
      btn.addEventListener("click", () => {
        document.getElementById("po-search-input").value = btn.dataset.part;
        setPoViewMode("all");
      });
    });
    return;
  }

  thead.innerHTML = `<tr>
    <th scope="col">Dòng</th>
    <th scope="col">PO Number</th>
    <th scope="col">Mã hàng (Part No)</th>
    <th scope="col">Hạn giao</th>
    <th scope="col" class="num">SL Đặt gốc</th>
    <th scope="col" class="num">Đã trừ trên Sổ</th>
    <th scope="col" class="num">Tồn hiện tại (pcs)</th>
    <th scope="col">Lịch sử trừ / Ghi chú sửa tay</th>
    <th scope="col">Sửa tay tồn PO</th>
  </tr>`;

  let rows = d.rows || [];
  if (state.poViewMode === "open") {
    rows = rows.filter((r) => r.current_balance > 0);
  } else if (state.poViewMode === "manual") {
    rows = rows.filter((r) => r.is_manual);
  }
  if (q) {
    rows = rows.filter(
      (r) =>
        r.po_num.toLowerCase().includes(q) ||
        r.item.toLowerCase().includes(q) ||
        (r.part_name || "").toLowerCase().includes(q)
    );
  }

  if (!rows.length) {
    tbody.innerHTML = `<tr><td colspan="9" class="empty-cell">Không có dòng PO nào khớp bộ lọc hiện tại. (Chuyển sang "Tất cả PO" nếu muốn sửa tay tăng lại PO đã về 0).</td></tr>`;
    return;
  }

  tbody.innerHTML = rows
    .map((r) => {
      const key = `${r.po_num}|${r.item}`;
      const isEditing = state.editingPoKey === key;
      const dedEntries = Object.entries(r.deductions_by_date || {});
      const dedText = dedEntries.length
        ? dedEntries.map(([dt, qty]) => `${dt.slice(5)}: -${fmtInt(qty)}`).join(" · ")
        : "";
      const manualBadge = r.is_manual
        ? `<span class="pill pill-warning">Đã sửa tay (${r.manual_delta_pcs >= 0 ? "+" : ""}${fmtInt(r.manual_delta_pcs)})</span>`
        : "";
      const noteCombined = [manualBadge, r.manual_note ? esc(r.manual_note) : "", esc(dedText)]
        .filter(Boolean)
        .join(" ");

      const balPillCls = r.current_balance > 0 ? "pill-success" : "pill-neutral";
      const editCell = isEditing
        ? `<div class="inline-edit-wrap">
            <input type="text" class="inline-edit-input" inputmode="numeric" value="${r.current_balance}" aria-label="Số tồn mới cho PO ${esc(r.po_num)}" data-input-bal="${esc(key)}" data-po="${esc(r.po_num)}" data-item="${esc(r.item)}">
            <input type="text" class="inline-note-input" placeholder="Ghi chú (tùy chọn)" value="${esc(r.manual_note || "")}" aria-label="Ghi chú sửa tay" data-input-note="${esc(key)}" data-po="${esc(r.po_num)}" data-item="${esc(r.item)}">
            <button type="button" class="btn-xs btn-xs-primary btn-save-po-edit" data-po="${esc(r.po_num)}" data-item="${esc(r.item)}" data-key="${esc(key)}">Lưu</button>
            <button type="button" class="btn-xs btn-cancel-po-edit">Hủy</button>
          </div>`
        : `<button type="button" class="btn-xs btn-start-po-edit" data-key="${esc(key)}">Sửa tồn</button>`;

      return `<tr>
        <td class="num">#${r.row_index}</td>
        <td><code>${esc(r.po_num)}</code></td>
        <td><strong>${esc(r.item)}</strong></td>
        <td>${esc(r.reqd_date || "—")}</td>
        <td class="num">${fmtInt(r.ord_qty)}</td>
        <td class="num">${fmtInt(r.total_deducted_in_app)}</td>
        <td class="num"><span class="pill ${balPillCls}">${fmtInt(r.current_balance)}</span></td>
        <td>${noteCombined || '<span class="muted-line">—</span>'}</td>
        <td>${editCell}</td>
      </tr>`;
    })
    .join("");

  tbody.querySelectorAll(".btn-start-po-edit").forEach((btn) => {
    btn.addEventListener("click", () => {
      state.editingPoKey = btn.dataset.key;
      renderPoLedgerTableRows();
      const inp = tbody.querySelector(`input[data-input-bal="${CSS.escape(btn.dataset.key)}"]`);
      if (inp) {
        inp.focus();
        inp.select();
      }
    });
  });

  tbody.querySelectorAll(".btn-cancel-po-edit").forEach((btn) => {
    btn.addEventListener("click", () => {
      state.editingPoKey = null;
      renderPoLedgerTableRows();
    });
  });

  tbody.querySelectorAll(".btn-save-po-edit").forEach((btn) => {
    btn.addEventListener("click", () => saveInlinePoEdit(btn.dataset.po, btn.dataset.item, btn.dataset.key, btn));
  });

  tbody.querySelectorAll(".inline-edit-input, .inline-note-input").forEach((inp) => {
    inp.addEventListener("keydown", (e) => {
      if (e.isComposing) return;
      if (e.key === "Enter") {
        e.preventDefault();
        const key = inp.dataset.inputBal || inp.dataset.inputNote;
        saveInlinePoEdit(inp.dataset.po, inp.dataset.item, key, null);
      } else if (e.key === "Escape") {
        e.preventDefault();
        e.stopPropagation();
        state.editingPoKey = null;
        renderPoLedgerTableRows();
      }
    });
  });
}

async function saveInlinePoEdit(poNum, item, key, btnEl = null) {
  if (state.poBusy) return;
  const tbody = document.getElementById("tbody-po-ledger");
  const balInp = tbody.querySelector(`input[data-input-bal="${CSS.escape(key)}"]`);
  const noteInp = tbody.querySelector(`input[data-input-note="${CSS.escape(key)}"]`);
  const rawVal = (balInp?.value || "").trim().replaceAll(",", "");
  if (!/^\d+$/.test(rawVal)) {
    showPoFeedback("Số lượng tồn sửa tay phải là số nguyên lớn hơn hoặc bằng 0.", true);
    balInp?.focus();
    return;
  }
  state.poBusy = true;
  if (btnEl) btnEl.disabled = true;
  try {
    const res = await fetch("/api/po-ledger/manual-edit", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        po_num: poNum,
        item,
        new_balance: Number(rawVal),
        note: noteInp?.value || "",
      }),
    });
    const data = await res.json();
    if (!res.ok || !data.ok) {
      showPoFeedback(data.message || "Không thể lưu chỉnh sửa tồn PO.", true);
      return;
    }
    state.editingPoKey = null;
    resetReconcileReport();
    await loadPoLedger();
    showPoFeedback(
      `Đã cập nhật tồn PO ${data.po_num} (${data.item}): ${fmtInt(data.old_balance)} -> ${fmtInt(data.new_balance)} pcs.`
    );
  } catch (err) {
    showPoFeedback(`Lỗi kết nối khi lưu tồn PO: ${err.message}`, true);
  } finally {
    state.poBusy = false;
    if (btnEl) btnEl.disabled = false;
  }
}

function setPoViewMode(mode) {
  state.poViewMode = mode;
  state.editingPoKey = null;
  document.querySelectorAll("#po-view-pills .date-pill-btn").forEach((b) => {
    b.classList.toggle("is-active", b.dataset.poView === mode);
  });
  renderPoLedgerTableRows();
}

async function openPoLedgerDialog(opts = {}) {
  hidePoFeedback();
  if (opts.filterPart !== undefined) {
    document.getElementById("po-search-input").value = opts.filterPart;
  }
  if (opts.viewMode) {
    setPoViewMode(opts.viewMode);
  }
  if (opts.openReconcile) {
    document.getElementById("panel-po-reconcile").hidden = false;
  }
  await loadPoLedger();
  if (!poLedgerDialog.open) {
    poLedgerDialog.showModal();
  }
}

// Wire File 1 Card & Modal Actions
document.getElementById("btn-inspect-po").addEventListener("click", () => openPoLedgerDialog());

document.getElementById("link-po-export").addEventListener("click", (e) => {
  if (!state.poLedger?.initialized) {
    e.preventDefault();
    showPoFeedback("Chưa có dữ liệu Sổ Tồn PO để xuất Excel; hãy nạp Sổ gốc trước.", true);
  }
});

async function pickDesktopExcelFile(slot) {
  if (!state.nativeFileDialog || state.pickerBusy) return null;
  state.pickerBusy = true;
  try {
    const fd = new FormData();
    fd.append("slot", slot);
    const res = await fetch("/api/desktop/pick-file", { method: "POST", body: fd });
    if (res.status === 404) {
      state.nativeFileDialog = false;
      return null;
    }
    const data = await res.json();
    if (!res.ok || !data.ok) {
      return { error: data.message || "Không thể mở tệp đã chọn." };
    }
    return data;
  } catch {
    return null;
  } finally {
    state.pickerBusy = false;
  }
}

async function materializeUploadFile(file, fieldLabel, onReselect = null) {
  try {
    const buf = await file.arrayBuffer();
    return new File([buf], file.name, {
      type: file.type || "application/octet-stream",
      lastModified: file.lastModified,
    });
  } catch {
    const err = new Error(
      `Tệp "${file.name}" (${fieldLabel}) vừa được chỉnh sửa hoặc lưu lại trong Excel / WPS sau khi đã chọn vào ứng dụng. Vui lòng bấm chọn lại tệp để nạp dữ liệu mới nhất.`
    );
    err.errorCode = "FILE_CHANGED_ON_DISK";
    err.fileName = file.name;
    err.fieldLabel = fieldLabel;
    err.onReselect = onReselect;
    throw err;
  }
}

async function triggerInitPoPicker() {
  if (state.nativeFileDialog) {
    const picked = await pickDesktopExcelFile("po_init");
    if (picked) {
      if (!picked.cancelled && !picked.error) {
        await uploadPoInitSource({ token: picked.token, name: picked.name });
      } else if (picked.error) {
        await openPoLedgerDialog();
        showPoFeedback(picked.error, true);
      }
      return;
    }
  }
  inputPoInitFile.value = "";
  inputPoInitFile.click();
}

async function triggerAppendPoPicker() {
  if (!state.poLedger?.initialized) {
    openPoLedgerDialog();
    showPoFeedback("Vui lòng bấm 'Tải file lên (Sổ gốc)' để nạp bảng tồn PO ban đầu trước khi cộng dồn PO mới.", true);
    return;
  }
  if (state.nativeFileDialog) {
    const picked = await pickDesktopExcelFile("po_append");
    if (picked) {
      if (!picked.cancelled && !picked.error) {
        await uploadPoAppendSource({ token: picked.token, name: picked.name });
      } else if (picked.error) {
        await openPoLedgerDialog();
        showPoFeedback(picked.error, true);
      }
      return;
    }
  }
  inputPoAppendFile.value = "";
  inputPoAppendFile.click();
}

document.getElementById("btn-po-init").addEventListener("click", triggerInitPoPicker);
document.getElementById("btn-modal-po-init").addEventListener("click", triggerInitPoPicker);
document.getElementById("btn-po-append").addEventListener("click", triggerAppendPoPicker);
document.getElementById("btn-modal-po-append").addEventListener("click", triggerAppendPoPicker);

document.getElementById("btn-po-reconcile").addEventListener("click", () => {
  openPoLedgerDialog({ openReconcile: true });
});

document.getElementById("btn-modal-toggle-reconcile").addEventListener("click", () => {
  const p = document.getElementById("panel-po-reconcile");
  p.hidden = !p.hidden;
});
document.getElementById("btn-close-reconcile").addEventListener("click", () => {
  document.getElementById("panel-po-reconcile").hidden = true;
});

document.getElementById("btn-modal-toggle-add-po").addEventListener("click", () => {
  const p = document.getElementById("panel-po-manual-add");
  p.hidden = !p.hidden;
  if (!p.hidden) document.getElementById("add-po-num").focus();
});
document.getElementById("btn-close-manual-add").addEventListener("click", () => {
  document.getElementById("panel-po-manual-add").hidden = true;
});

async function uploadPoAppendSource(src) {
  if (!src || state.poBusy) return;
  state.poBusy = true;
  try {
    const fd = new FormData();
    if (src.token) {
      fd.append("file_token", src.token);
    } else if (src.file) {
      fd.append("file", await materializeUploadFile(src.file, "File PO mới"));
    }
    const res = await fetch("/api/po-ledger/append-new", { method: "POST", body: fd });
    const data = await res.json();
    if (!res.ok || !data.ok) {
      if (!poLedgerDialog.open) poLedgerDialog.showModal();
      showPoFeedback(data.message || "Không thể cộng dồn file PO mới.", true);
      return;
    }
    clearError();
    resetReconcileReport();
    await loadPoLedger();
    if (!poLedgerDialog.open) poLedgerDialog.showModal();
    showPoFeedback(
      `Cộng dồn thành công từ "${src.name}": Thêm nối tiếp ${fmtInt(data.added_count)} PO mới (+${fmtInt(data.added_total_pcs)} pcs), tự bỏ qua ${fmtInt(data.skipped_existing_count)} PO đã tồn tại.`
    );
  } catch (err) {
    if (!poLedgerDialog.open) poLedgerDialog.showModal();
    showPoFeedback(`Lỗi khi cộng dồn PO mới: ${err.message}`, true);
  } finally {
    state.poBusy = false;
  }
}

async function uploadPoAppendFile(f) {
  if (!f) return;
  await uploadPoAppendSource({ file: f, name: f.name });
}

async function uploadPoInitSource(src) {
  if (!src || state.poBusy) return;
  if (state.poLedger?.initialized) {
    const choice = await askPoReplaceConfirmation(src.name);
    if (choice === "cancel") {
      inputPoInitFile.value = "";
      return;
    }
    if (choice === "append") {
      inputPoInitFile.value = "";
      await uploadPoAppendSource(src);
      return;
    }
  }
  state.poBusy = true;
  try {
    const fd = new FormData();
    if (src.token) {
      fd.append("file_token", src.token);
    } else if (src.file) {
      fd.append("file", await materializeUploadFile(src.file, "File Sổ Tồn PO gốc"));
    }
    const res = await fetch("/api/po-ledger/init", { method: "POST", body: fd });
    const data = await res.json();
    if (!res.ok || !data.ok) {
      await openPoLedgerDialog();
      showPoFeedback(data.message || "Không thể nạp file Sổ Tồn PO.", true);
      return;
    }
    clearError();
    resetReconcileReport();
    await loadPoLedger();
    if (!poLedgerDialog.open) poLedgerDialog.showModal();
    showPoFeedback(
      `Đã nạp Sổ Tồn PO gốc "${src.name}": ${fmtInt(data.open_po_rows)} PO đang mở (${fmtInt(data.total_remaining_pcs)} pcs).`
    );
  } catch (err) {
    await openPoLedgerDialog();
    showPoFeedback(`Lỗi khi nạp Sổ Tồn PO: ${err.message}`, true);
  } finally {
    state.poBusy = false;
    inputPoInitFile.value = "";
  }
}

async function uploadPoInitFile(f) {
  if (!f) return;
  await uploadPoInitSource({ file: f, name: f.name });
}

inputPoInitFile.addEventListener("change", () => {
  const f = inputPoInitFile.files?.[0];
  if (f) uploadPoInitFile(f);
});

inputPoAppendFile.addEventListener("change", () => {
  const f = inputPoAppendFile.files?.[0];
  if (f) uploadPoAppendFile(f);
  inputPoAppendFile.value = "";
});

document.getElementById("btn-modal-po-undo").addEventListener("click", async (e) => {
  if (state.poBusy) return;
  const btn = e.currentTarget;
  state.poBusy = true;
  btn.disabled = true;
  try {
    const res = await fetch("/api/po-ledger/undo", { method: "POST" });
    const data = await res.json();
    if (!res.ok || !data.ok) {
      showPoFeedback(data.message || "Không thể hoàn tác.", true);
      return;
    }
    resetReconcileReport();
    await loadPoLedger();
    showPoFeedback(data.restored_action || "Đã hoàn tác về trạng thái trước đó.");
  } catch (err) {
    showPoFeedback(`Lỗi kết nối khi hoàn tác: ${err.message}`, true);
  } finally {
    state.poBusy = false;
    renderPoLedgerModal();
  }
});

document.getElementById("form-po-manual-add").addEventListener("submit", async (e) => {
  e.preventDefault();
  if (state.poBusy) return;
  const rawBal = (document.getElementById("add-po-bal").value || "").trim().replaceAll(",", "");
  if (!/^\d+$/.test(rawBal) || Number(rawBal) <= 0) {
    showPoFeedback("Số lượng tồn PO thêm mới phải là số nguyên dương (> 0).", true);
    document.getElementById("add-po-bal").focus();
    return;
  }
  const submitBtn = e.currentTarget.querySelector('button[type="submit"]');
  state.poBusy = true;
  if (submitBtn) submitBtn.disabled = true;
  try {
    const payload = {
      po_num: document.getElementById("add-po-num").value.trim(),
      item: document.getElementById("add-po-item").value.trim(),
      balance_pcs: Number(rawBal),
      reqd_date: document.getElementById("add-po-reqd").value || null,
      note: document.getElementById("add-po-note").value.trim(),
    };
    const res = await fetch("/api/po-ledger/manual-add", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    });
    const data = await res.json();
    if (!res.ok || !data.ok) {
      showPoFeedback(data.message || "Không thể thêm dòng PO thủ công.", true);
      return;
    }
    document.getElementById("form-po-manual-add").reset();
    document.getElementById("panel-po-manual-add").hidden = true;
    document.getElementById("po-search-input").value = data.item;
    resetReconcileReport();
    await loadPoLedger();
    showPoFeedback(`Đã thêm dòng PO ${data.po_num} (${data.item}: +${fmtInt(data.balance_pcs)} pcs) vào cuối hàng đợi FIFO.`);
  } catch (err) {
    showPoFeedback(`Lỗi kết nối khi thêm dòng PO: ${err.message}`, true);
  } finally {
    state.poBusy = false;
    if (submitBtn) submitBtn.disabled = false;
  }
});

document.getElementById("po-search-input").addEventListener("input", renderPoLedgerTableRows);
document.querySelectorAll("#po-view-pills .date-pill-btn").forEach((btn) => {
  btn.addEventListener("click", () => setPoViewMode(btn.dataset.poView));
});

// Reconcile Customer PO Balance Form
document.getElementById("input-reconcile-file").addEventListener("change", async (e) => {
  const cutoffInput = document.getElementById("input-reconcile-cutoff");
  const f = e.target.files?.[0];
  if (!f) {
    cutoffInput.value = "";
    return;
  }
  const fd = new FormData();
  fd.append("kind", "po_cutoff");
  fd.append("file", f);
  try {
    const res = await fetch("/api/inspect-file", { method: "POST", body: fd });
    const data = await res.json();
    cutoffInput.value = res.ok && data.detected_cutoff_date ? data.detected_cutoff_date : "";
  } catch {
    cutoffInput.value = "";
  }
});

document.getElementById("form-po-reconcile").addEventListener("submit", async (e) => {
  e.preventDefault();
  const f = document.getElementById("input-reconcile-file").files?.[0];
  const cutoff = document.getElementById("input-reconcile-cutoff").value;
  if (!f) {
    showPoFeedback("Vui lòng chọn file PO Balance khách gửi để đối chiếu.", true);
    return;
  }
  if (!cutoff) {
    showPoFeedback("Vui lòng chọn Ngày khách chốt tồn PO.", true);
    document.getElementById("input-reconcile-cutoff").focus();
    return;
  }
  const runBtn = document.getElementById("btn-run-reconcile");
  runBtn.disabled = true;
  try {
    const fd = new FormData();
    fd.append("file", await materializeUploadFile(f, "File PO Balance khách gửi"));
    fd.append("cutoff_date", cutoff);
    const res = await fetch("/api/po-ledger/reconcile", { method: "POST", body: fd });
    const data = await res.json();
    if (!res.ok || !data.ok) {
      showPoFeedback(data.message || "Không thể đối chiếu file PO Balance của khách.", true);
      return;
    }
    hidePoFeedback();
    state.reconcileReport = data;
    const hasDiscrepancies =
      data.summary.mismatch_count > 0 ||
      data.summary.only_in_customer_count > 0 ||
      data.summary.only_in_app_count > 0;
    state.reconcileFilter = hasDiscrepancies ? "ISSUE" : "ALL";
    renderReconcileReport();
  } catch (err) {
    showPoFeedback(`Lỗi kết nối khi đối chiếu PO Balance: ${err.message}`, true);
  } finally {
    runBtn.disabled = false;
  }
});

function renderReconcileReport() {
  const rep = state.reconcileReport;
  if (!rep) return;
  const box = document.getElementById("reconcile-results-box");
  box.hidden = false;

  const s = rep.summary;
  const overallBadge = rep.is_exact_match
    ? `<span class="pill pill-success">Chính xác 100% với bảng khách chốt ngày ${esc(rep.cutoff_date)}</span>`
    : `<span class="pill pill-warning">Phát hiện dòng chênh lệch cần kiểm tra tại ngày chốt ${esc(rep.cutoff_date)}</span>`;

  document.getElementById("reconcile-summary-bar").innerHTML = `
    ${overallBadge}
    <span class="pill pill-success">Khớp: ${fmtInt(s.match_count)} PO</span>
    <span class="pill ${s.mismatch_count ? "pill-danger" : "pill-neutral"}">Lệch tồn: ${fmtInt(s.mismatch_count)} PO</span>
    <span class="pill ${s.only_in_customer_count ? "pill-warning" : "pill-neutral"}">Chỉ có ở khách: ${fmtInt(s.only_in_customer_count)} PO</span>
    <span class="pill pill-info">PO mới trên App: ${fmtInt(s.only_in_app_count)} PO</span>
  `;

  document.querySelectorAll("#reconcile-filter-pills .date-pill-btn").forEach((b) => {
    b.classList.toggle("is-active", b.dataset.recFilter === state.reconcileFilter);
  });

  let rows = rep.rows || [];
  if (state.reconcileFilter === "ISSUE") {
    rows = rows.filter((r) => r.status !== "MATCH");
  } else if (state.reconcileFilter !== "ALL") {
    rows = rows.filter((r) => r.status === state.reconcileFilter);
  }

  const tbody = document.getElementById("tbody-reconcile");
  if (!rows.length) {
    tbody.innerHTML = `<tr><td colspan="9" class="empty-cell">Không có dòng PO nào trong nhóm lọc này.</td></tr>`;
    return;
  }

  const statusMeta = {
    MATCH: { label: "Khớp 100%", cls: "pill-success" },
    MISMATCH: { label: "Lệch số tồn", cls: "pill-danger" },
    ONLY_IN_CUSTOMER: { label: "Thiếu trên App", cls: "pill-warning" },
    ONLY_IN_APP: { label: "PO mới trên App", cls: "pill-info" },
  };

  tbody.innerHTML = rows
    .map((r) => {
      const sm = statusMeta[r.status] || { label: r.status, cls: "pill-neutral" };
      const manualTag = r.manual_delta_pcs
        ? `<span class="pill pill-warning">Sửa tay ${r.manual_delta_pcs > 0 ? "+" : ""}${fmtInt(r.manual_delta_pcs)}</span> ${esc(r.manual_note || "")}`
        : "—";
      return `<tr>
        <td><span class="pill ${sm.cls}">${sm.label}</span></td>
        <td><code>${esc(r.po_num)}</code></td>
        <td><strong>${esc(r.item)}</strong></td>
        <td class="num">${fmtInt(r.customer_balance)}</td>
        <td class="num"><strong>${fmtInt(r.app_balance_at_cutoff)}</strong></td>
        <td class="num">${r.shipped_after_cutoff ? `+${fmtInt(r.shipped_after_cutoff)}` : "0"}</td>
        <td class="num">${fmtInt(r.app_current_balance)}</td>
        <td class="num"><strong>${r.diff_pcs > 0 ? "+" : ""}${fmtInt(r.diff_pcs)}</strong></td>
        <td>${manualTag}</td>
      </tr>`;
    })
    .join("");
}

document.querySelectorAll("#reconcile-filter-pills .date-pill-btn").forEach((btn) => {
  btn.addEventListener("click", () => {
    state.reconcileFilter = btn.dataset.recFilter;
    renderReconcileReport();
  });
});

// ============================================================================
// FILE 2 (Warehouse) & FILE 3 (Schedule): Upload vs Click-to-Inspect Viewers
// ============================================================================
function wireSlotCardDragDrop(slotId, onFilesDropped) {
  const slot = document.getElementById(slotId);
  ["dragenter", "dragover"].forEach((evName) => {
    slot.addEventListener(evName, (e) => {
      e.preventDefault();
      slot.classList.add("is-dragover");
    });
  });
  ["dragleave", "drop"].forEach((evName) => {
    slot.addEventListener(evName, (e) => {
      e.preventDefault();
      slot.classList.remove("is-dragover");
    });
  });
  slot.addEventListener("drop", (e) => {
    if (e.dataTransfer?.files?.length) {
      onFilesDropped(e.dataTransfer.files);
    }
  });
}

wireSlotCardDragDrop("slot-po", (files) => {
  if (files?.[0]) uploadPoInitFile(files[0]);
});

// --- File 2: Warehouse ---
async function triggerWarehousePicker() {
  if (state.nativeFileDialog) {
    const picked = await pickDesktopExcelFile("warehouse");
    if (picked) {
      if (!picked.cancelled && !picked.error) {
        fileWh.value = "";
        state.warehouseLocal = { token: picked.token, name: picked.name, size: picked.size };
        await handleWarehouseFileChange();
      } else if (picked.error) {
        showError({ error_code: "MISSING_SOURCE", message: picked.error });
      }
      return;
    }
  }
  fileWh.value = "";
  fileWh.click();
}

document.getElementById("btn-upload-warehouse").addEventListener("click", triggerWarehousePicker);
document.getElementById("btn-modal-upload-wh").addEventListener("click", triggerWarehousePicker);
document.getElementById("btn-inspect-warehouse").addEventListener("click", () => {
  renderWarehouseModal();
  warehouseDialog.showModal();
});
document.getElementById("btn-view-warehouse-sm").addEventListener("click", () => {
  renderWarehouseModal();
  warehouseDialog.showModal();
});
document.getElementById("wh-search-input").addEventListener("input", renderWarehouseModal);

async function handleWarehouseFileChange() {
  clearError();
  const slot = document.getElementById("slot-warehouse");
  const nameSpan = document.getElementById("name-warehouse");
  const metaEl = document.getElementById("meta-warehouse");
  const f = fileWh.files?.[0] || null;
  const localWh = f ? null : state.warehouseLocal;
  if (f) state.warehouseLocal = null;
  state.warehouseDetail = null;
  metaEl.hidden = true;

  if (!f && !localWh) {
    slot.classList.remove("has-file");
    nameSpan.textContent = "Chưa chọn file";
    renderWarehouseModal();
    return;
  }
  const dispName = localWh ? localWh.name : f.name;
  const dispSize = localWh ? localWh.size : f.size;
  nameSpan.textContent = `${dispName} (${fmtBytes(dispSize)})`;

  try {
    const fd = new FormData();
    fd.append("kind", "warehouse");
    if (localWh) {
      fd.append("file_token", localWh.token);
    } else {
      fd.append("file", await materializeUploadFile(f, "File 2 — Kho đóng gói", triggerWarehousePicker));
    }
    const res = await fetch("/api/inspect-file", { method: "POST", body: fd });
    const data = await res.json();
    if (!res.ok || !data.ok) {
      slot.classList.remove("has-file");
      renderWarehouseModal();
      showError(data);
      return;
    }
    slot.classList.add("has-file");
    state.warehouseDetail = data;
    const lotBadge = (data.lot_groups || []).join(" + ");
    metaEl.textContent = `Đã đọc ${data.total_rows} dòng: ${data.total_pallets} Pallet · ${fmtInt(data.total_boxes)} thùng · ${fmtInt(data.total_pcs)} pcs (Lô: ${lotBadge}) — Bấm vào ô để xem bảng`;
    metaEl.hidden = false;
    if (data.detected_delivery_date) {
      inputDeliveryDate.value = data.detected_delivery_date;
      highlightActiveDatePill();
    }
    renderWarehouseModal();
  } catch (err) {
    slot.classList.remove("has-file");
    renderWarehouseModal();
    if (err?.errorCode === "FILE_CHANGED_ON_DISK") {
      showError({
        error_code: err.errorCode,
        message: err.message,
        fileName: err.fileName,
        onReselect: err.onReselect,
      });
    }
  }
}

fileWh.addEventListener("change", () => {
  state.warehouseLocal = null;
  handleWarehouseFileChange();
});
wireSlotCardDragDrop("slot-warehouse", (files) => {
  state.warehouseLocal = null;
  fileWh.files = files;
  handleWarehouseFileChange();
});

function renderWarehouseModal() {
  const d = state.warehouseDetail;
  const kpiStrip = document.getElementById("wh-kpi-strip");
  const tbody = document.getElementById("tbody-wh-detail");
  if (!d) {
    kpiStrip.hidden = true;
    tbody.innerHTML = `<tr><td colspan="11" class="empty-cell">Chưa tải File 2 (Chi tiết đóng gói của Kho). Bấm nút <strong>Tải file Kho lên</strong> ở góc trên để chọn file <code>tpv DD.MM.xlsm</code>.</td></tr>`;
    return;
  }

  kpiStrip.hidden = false;
  document.getElementById("wh-kpi-date").textContent = d.detected_delivery_date || "Theo tên file";
  document.getElementById("wh-kpi-file").textContent = d.filename;
  document.getElementById("wh-kpi-pallets").textContent = `${d.total_pallets} Pallet`;
  document.getElementById("wh-kpi-rows").textContent = `${d.total_rows} dòng đóng gói`;
  document.getElementById("wh-kpi-boxes").textContent = `${fmtInt(d.total_boxes)} thùng`;
  document.getElementById("wh-kpi-lots").textContent = `Nhóm Lô: ${(d.lot_groups || []).join(", ")}`;
  document.getElementById("wh-kpi-pcs").textContent = `${fmtInt(d.total_pcs)} pcs`;

  const q = (document.getElementById("wh-search-input").value || "").trim().toLowerCase();
  const rows = (d.rows || []).filter(
    (r) =>
      !q ||
      r.part_no.toLowerCase().includes(q) ||
      r.lot_no.toLowerCase().includes(q) ||
      `pallet ${r.pallet_no}`.includes(q) ||
      String(r.pallet_no) === q
  );

  if (!rows.length) {
    tbody.innerHTML = `<tr><td colspan="11" class="empty-cell">Không tìm thấy dòng đóng gói nào khớp từ khóa.</td></tr>`;
    return;
  }

  const caseBadge = (c) => {
    if (c === "full_and_odd") return `<span class="pill pill-warning">Chẵn + Thùng lẻ (Vàng)</span>`;
    if (c === "odd_only") return `<span class="pill pill-success">Chỉ thùng lẻ (Xanh)</span>`;
    return `<span class="pill pill-neutral">Thùng chẵn</span>`;
  };

  tbody.innerHTML = rows
    .map((r) => {
      const lotCls = r.lot_prefix === "B" ? "pill-warning" : "pill-info";
      return `<tr>
        <td class="num">${r.stt}</td>
        <td>${r.is_first_in_pallet ? `<strong>Pallet ${r.pallet_no}</strong>` : `<span class="muted-line">↳ Pallet ${r.pallet_no}</span>`}</td>
        <td><strong>${esc(r.part_no)}</strong></td>
        <td><code>${esc(r.lot_no)}</code></td>
        <td><span class="pill ${lotCls}">Lô ${esc(r.lot_prefix)}</span></td>
        <td class="num">${fmtInt(r.full_boxes)}</td>
        <td class="num">${fmtInt(r.std_pcs_per_box)}</td>
        <td class="num">${r.odd_pcs ? `<strong>${fmtInt(r.odd_pcs)}</strong>` : "0"}</td>
        <td class="num">${fmtInt(r.total_boxes)}</td>
        <td class="num"><strong>${fmtInt(r.total_pcs)}</strong></td>
        <td>${caseBadge(r.pack_case)}</td>
      </tr>`;
    })
    .join("");
}

// --- File 3: Schedule / Hang Xuat ---
async function triggerSchedulePicker() {
  if (state.nativeFileDialog) {
    const picked = await pickDesktopExcelFile("schedule");
    if (picked) {
      if (!picked.cancelled && !picked.error) {
        fileSc.value = "";
        state.scheduleLocal = { token: picked.token, name: picked.name, size: picked.size };
        await handleScheduleFileChange();
      } else if (picked.error) {
        showError({ error_code: "MISSING_SOURCE", message: picked.error });
      }
      return;
    }
  }
  fileSc.value = "";
  fileSc.click();
}

document.getElementById("btn-upload-schedule").addEventListener("click", triggerSchedulePicker);
document.getElementById("btn-modal-upload-sc").addEventListener("click", triggerSchedulePicker);
document.getElementById("btn-inspect-schedule").addEventListener("click", () => {
  renderScheduleModal();
  scheduleDialog.showModal();
});
document.getElementById("btn-view-schedule-sm").addEventListener("click", () => {
  renderScheduleModal();
  scheduleDialog.showModal();
});
document.getElementById("btn-clear-schedule").addEventListener("click", () => {
  state.scheduleLocal = null;
  fileSc.value = "";
  handleScheduleFileChange();
});
document.getElementById("sc-search-input").addEventListener("input", renderScheduleModal);
document.getElementById("sc-only-active-date").addEventListener("change", renderScheduleModal);

async function handleScheduleFileChange() {
  clearError();
  const slot = document.getElementById("slot-schedule");
  const nameSpan = document.getElementById("name-schedule");
  const clearBtn = document.getElementById("btn-clear-schedule");
  const f = fileSc.files?.[0] || null;
  const localSc = f ? null : state.scheduleLocal;
  if (f) state.scheduleLocal = null;
  state.scheduleDetail = null;
  renderScheduleDatePills([]);

  if (!f && !localSc) {
    slot.classList.remove("has-file");
    nameSpan.textContent = "Chưa chọn file (tùy chọn)";
    clearBtn.hidden = true;
    renderScheduleModal();
    return;
  }
  clearBtn.hidden = false;
  const dispName = localSc ? localSc.name : f.name;
  const dispSize = localSc ? localSc.size : f.size;
  nameSpan.textContent = `${dispName} (${fmtBytes(dispSize)})`;

  try {
    const fd = new FormData();
    fd.append("kind", "schedule");
    if (localSc) {
      fd.append("file_token", localSc.token);
    } else {
      fd.append("file", await materializeUploadFile(f, "File 3 — Lịch giao / Hàng xuất", triggerSchedulePicker));
    }
    const res = await fetch("/api/inspect-file", { method: "POST", body: fd });
    const data = await res.json();
    if (!res.ok || !data.ok) {
      slot.classList.remove("has-file");
      renderScheduleModal();
      showError(data);
      return;
    }
    slot.classList.add("has-file");
    state.scheduleDetail = data;
    renderScheduleDatePills(data.available_dates || []);
    renderScheduleModal();
  } catch (err) {
    slot.classList.remove("has-file");
    renderScheduleModal();
    if (err?.errorCode === "FILE_CHANGED_ON_DISK") {
      showError({
        error_code: err.errorCode,
        message: err.message,
        fileName: err.fileName,
        onReselect: err.onReselect,
      });
    }
  }
}

fileSc.addEventListener("change", () => {
  state.scheduleLocal = null;
  handleScheduleFileChange();
});
wireSlotCardDragDrop("slot-schedule", (files) => {
  state.scheduleLocal = null;
  fileSc.files = files;
  handleScheduleFileChange();
});

function renderScheduleDatePills(dates) {
  state.scheduleDates = dates;
  const bar = document.getElementById("schedule-dates-bar");
  const wrap = document.getElementById("schedule-date-pills");
  if (!dates || !dates.length) {
    bar.hidden = true;
    wrap.innerHTML = "";
    return;
  }
  bar.hidden = false;
  wrap.innerHTML = dates
    .map((iso) => {
      const [, m, d] = iso.split("-");
      return `<button type="button" class="date-pill-btn" data-iso="${esc(iso)}">${d}/${m}</button>`;
    })
    .join("");
  wrap.querySelectorAll(".date-pill-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      inputDeliveryDate.value = btn.dataset.iso;
      highlightActiveDatePill();
      renderScheduleModal();
    });
  });
  highlightActiveDatePill();
}

function highlightActiveDatePill() {
  const cur = inputDeliveryDate.value;
  document.querySelectorAll("#schedule-date-pills .date-pill-btn").forEach((btn) => {
    btn.classList.toggle("is-active", btn.dataset.iso === cur);
  });
}

inputDeliveryDate.addEventListener("change", () => {
  highlightActiveDatePill();
  if (scheduleDialog.open) renderScheduleModal();
});

function renderScheduleModal() {
  const d = state.scheduleDetail;
  const kpiStrip = document.getElementById("sc-kpi-strip");
  const activeFilterWrap = document.getElementById("sc-active-filter-wrap");
  const thead = document.getElementById("thead-sc-detail");
  const tbody = document.getElementById("tbody-sc-detail");

  if (!d) {
    kpiStrip.hidden = true;
    activeFilterWrap.hidden = true;
    thead.innerHTML = "";
    tbody.innerHTML = `<tr><td class="empty-cell">Chưa tải File 3 (Lịch giao KH / Hàng xuất). Bấm nút <strong>Tải file Lịch giao lên</strong> ở góc trên để chọn file.</td></tr>`;
    return;
  }

  kpiStrip.hidden = false;
  const curDate = inputDeliveryDate.value;
  const q = (document.getElementById("sc-search-input").value || "").trim().toLowerCase();

  if (d.schedule_type === "kh_plan") {
    activeFilterWrap.hidden = false;
    const dates = d.available_dates || [];
    const selPcs = curDate && d.totals_by_date?.[curDate] !== undefined ? d.totals_by_date[curDate] : 0;

    document.getElementById("sc-kpi-type").textContent = "Lịch giao KH nhiều ngày";
    document.getElementById("sc-kpi-file").textContent = d.filename;
    document.getElementById("sc-kpi-parts").textContent = `${d.total_parts} mã`;
    document.getElementById("sc-kpi-dates").textContent = `${dates.length} cột ngày giao`;
    document.getElementById("sc-kpi-selected-pcs").textContent = `${fmtInt(selPcs)} pcs`;
    document.getElementById("sc-kpi-selected-date").textContent = curDate
      ? `Ngày đang chọn: ${curDate}`
      : "Bấm vào tiêu đề ngày để chọn";
    document.getElementById("sc-kpi-total-pcs").textContent = `${fmtInt(d.total_pcs)} pcs`;

    const dateHeaders = dates
      .map((iso) => {
        const [, mm, dd] = iso.split("-");
        const cls = iso === curDate ? "num col-active-date" : "num";
        return `<th scope="col" class="${cls}">
          <button type="button" class="th-date-btn" data-pick-date="${esc(iso)}" title="Chọn ngày giao ${esc(iso)}">${dd}/${mm}</button>
        </th>`;
      })
      .join("");
    thead.innerHTML = `<tr><th scope="col">Mã hàng (Part No)</th>${dateHeaders}<th scope="col" class="num">Tổng lịch</th></tr>`;

    thead.querySelectorAll(".th-date-btn").forEach((btn) => {
      btn.addEventListener("click", () => {
        inputDeliveryDate.value = btn.dataset.pickDate;
        highlightActiveDatePill();
        renderScheduleModal();
      });
    });

    const onlyActive = document.getElementById("sc-only-active-date").checked && Boolean(curDate);
    const rows = (d.rows || []).filter((r) => {
      if (q && !r.part_no.toLowerCase().includes(q)) return false;
      if (onlyActive && !(r.quantities_by_date?.[curDate] > 0)) return false;
      return true;
    });

    if (!rows.length) {
      tbody.innerHTML = `<tr><td colspan="${dates.length + 2}" class="empty-cell">Không có mã hàng nào khớp điều kiện lọc.</td></tr>`;
      return;
    }

    tbody.innerHTML = rows
      .map((r) => {
        const cols = dates
          .map((iso) => {
            const val = r.quantities_by_date?.[iso] || 0;
            const cls = iso === curDate ? "num col-active-date" : "num";
            return `<td class="${cls}">${val ? fmtInt(val) : '<span class="muted-line">—</span>'}</td>`;
          })
          .join("");
        return `<tr>
          <td><strong>${esc(r.part_no)}</strong></td>
          ${cols}
          <td class="num"><strong>${fmtInt(r.total_pcs)}</strong></td>
        </tr>`;
      })
      .join("");
  } else {
    activeFilterWrap.hidden = true;
    document.getElementById("sc-kpi-type").textContent = "Bảng Hàng xuất 1 ngày";
    document.getElementById("sc-kpi-file").textContent = d.filename;
    document.getElementById("sc-kpi-parts").textContent = `${d.total_parts} mã`;
    document.getElementById("sc-kpi-dates").textContent = "Sheet: HÀNG GIAO DO";
    document.getElementById("sc-kpi-selected-pcs").textContent = `${fmtInt(d.total_pcs)} pcs`;
    document.getElementById("sc-kpi-selected-date").textContent = curDate ? `Ngày giao: ${curDate}` : "1 ngày";
    document.getElementById("sc-kpi-total-pcs").textContent = `${fmtInt(d.total_pcs)} pcs`;

    thead.innerHTML = `<tr><th scope="col">STT</th><th scope="col">Mã hàng (Part No)</th><th scope="col" class="num">Số lượng cần xuất (pcs)</th></tr>`;
    const rows = (d.rows || []).filter((r) => !q || r.part_no.toLowerCase().includes(q));
    if (!rows.length) {
      tbody.innerHTML = `<tr><td colspan="3" class="empty-cell">File Hàng xuất hiện chưa có số lượng (> 0) hoặc không khớp mã tìm kiếm.</td></tr>`;
      return;
    }
    tbody.innerHTML = rows
      .map(
        (r, idx) => `<tr>
          <td class="num">${idx + 1}</td>
          <td><strong>${esc(r.part_no)}</strong></td>
          <td class="num"><strong>${fmtInt(r.qty_pcs)}</strong></td>
        </tr>`
      )
      .join("");
  }
}

// ============================================================================
// Preview, Generate & Results Rendering
// ============================================================================
function validateRequiredInputs() {
  if (!state.poLedger?.initialized) {
    showError({
      error_code: "LEDGER_NOT_INITIALIZED",
      message: "Vui lòng nạp bảng tồn PO gốc ở Ô File 1 trước (chỉ cần nạp 1 lần, các ngày sau ứng dụng tự nhớ).",
    });
    document.getElementById("slot-po").scrollIntoView({ behavior: "smooth" });
    return false;
  }
  if (!state.warehouseLocal && !fileWh.files?.length) {
    showError({
      error_code: "THIẾU FILE 2",
      message: "Vui lòng bấm 'Tải file lên' ở Ô File 2 để chọn file Chi tiết đóng gói xuất hàng của Kho (.xlsm / .xlsx).",
    });
    document.getElementById("btn-upload-warehouse").focus();
    return false;
  }
  if (!inputDeliveryDate.value) {
    showError({ error_code: "THIẾU NGÀY", message: "Vui lòng chọn Ngày xuất / giao hàng." });
    inputDeliveryDate.focus();
    return false;
  }
  return true;
}

async function buildGeneratorFormData() {
  const fd = new FormData();
  fd.append("delivery_date", inputDeliveryDate.value);
  if (inputDocDate.value) {
    fd.append("doc_date", inputDocDate.value);
  }

  if (state.warehouseLocal) {
    fd.append("warehouse_token", state.warehouseLocal.token);
  } else if (fileWh.files?.[0]) {
    fd.append(
      "warehouse",
      await materializeUploadFile(fileWh.files[0], "File 2 — Kho đóng gói", triggerWarehousePicker)
    );
  }

  if (state.scheduleLocal) {
    fd.append("schedule_token", state.scheduleLocal.token);
  } else if (fileSc.files?.[0]) {
    fd.append(
      "schedule",
      await materializeUploadFile(fileSc.files[0], "File 3 — Lịch giao / Hàng xuất", triggerSchedulePicker)
    );
  }

  const fileTh = document.getElementById("file-tong-hop");
  if (fileTh?.files?.[0]) {
    fd.append(
      "tong_hop",
      await materializeUploadFile(fileTh.files[0], "File Tổng hợp mẫu", () => {
        fileTh.value = "";
        fileTh.click();
      })
    );
  }

  return fd;
}

function renderPreviewTables(data) {
  emptyState.hidden = true;
  summaryPanel.hidden = false;

  const s = data.summary;
  const modeBadge = document.getElementById("summary-mode-badge");
  if (s.split_mode) {
    modeBadge.textContent = "Tách 2 bộ tờ khai: -1 (Lô B) & -2 (Lô V)";
    modeBadge.className = "pill pill-info";
  } else {
    modeBadge.textContent = "1 Bộ tờ khai duy nhất (Không đánh đuôi -1/-2)";
    modeBadge.className = "pill pill-success";
  }

  const schedLabel =
    data.schedule_kind === "kh_plan"
      ? "Đối chiếu từ Lịch giao KH nhiều ngày"
      : data.schedule_kind === "hang_xuat"
      ? "Đối chiếu từ File Hàng xuất ngày"
      : "Lấy trực tiếp theo SL thực đóng của Kho";

  document.getElementById("summary-invoice-heading").textContent = `${s.invoice_base_no} · Ngày giao ${s.delivery_date} (Ngày chứng từ: ${s.doc_date} · ${schedLabel})`;

  document.getElementById("summary-sets-breakdown").innerHTML = Object.entries(s.usd_by_set || {})
    .map(
      ([setNo, usd]) => `<div class="set-chip">
        <span>${esc(setNo)}</span>
        <strong class="num">${Number(usd).toLocaleString("en-US", { minimumFractionDigits: 2 })} USD</strong>
      </div>`
    )
    .join("");

  document.getElementById("kpi-pcs").textContent = `${fmtInt(s.total_pcs)} pcs`;
  document.getElementById("kpi-parts").textContent = `${s.total_parts} mã hàng`;
  document.getElementById("kpi-pallets").textContent = `${s.total_pallets} Pallet gỗ`;
  document.getElementById("kpi-ctns").textContent = `${fmtInt(s.total_ctns)} thùng`;
  document.getElementById("kpi-gw").textContent = `${Number(s.total_gw_kg).toLocaleString("en-US", { minimumFractionDigits: 2 })} kg`;
  document.getElementById("kpi-nw").textContent = `N.W: ${Number(s.total_nw_kg).toLocaleString("en-US", { minimumFractionDigits: 2 })} kg`;
  document.getElementById("kpi-usd").textContent = `${Number(s.total_usd).toLocaleString("en-US", { minimumFractionDigits: 2 })} USD`;
  document.getElementById("kpi-polines").textContent = `${s.total_po_lines} dòng cắt PO FIFO`;

  // Tab 1: Parts
  const partRows = data.part_rows || [];
  document.getElementById("count-parts").textContent = String(partRows.length);
  document.getElementById("tbody-parts").innerHTML = partRows
    .map(
      (r) => `<tr>
        <td><strong>${esc(r.part_no)}</strong></td>
        <td>${esc(r.part_name)}</td>
        <td class="num">${fmtInt(r.schedule_pcs)}</td>
        <td class="num">${fmtInt(r.warehouse_pcs)}</td>
        <td class="num"><span class="pill pill-success">Khớp (0)</span></td>
        <td class="num">${fmtInt(r.ctns)}</td>
        <td class="num">${esc(r.nw_kg)}</td>
        <td class="num">${esc(r.unit_price_usd)}</td>
        <td class="num"><strong>${Number(r.amount_usd).toLocaleString("en-US", { minimumFractionDigits: 2 })}</strong></td>
      </tr>`
    )
    .join("");

  // Tab 2: PO FIFO
  const poRows = data.po_rows || [];
  document.getElementById("count-po").textContent = String(poRows.length);
  document.getElementById("tbody-po").innerHTML = poRows
    .map((r) => {
      const badgeCls = r.suffix === "-1" ? "pill-warning" : r.suffix === "-2" ? "pill-info" : "pill-success";
      return `<tr>
        <td><span class="pill ${badgeCls}">${esc(r.set_name)}</span></td>
        <td><code>${esc(r.po_num)}</code></td>
        <td><strong>${esc(r.part_no)}</strong></td>
        <td>${esc(r.part_name)}</td>
        <td class="num">${fmtInt(r.start_balance)}</td>
        <td class="num"><strong>${fmtInt(r.qty_pcs)}</strong></td>
        <td class="num">${fmtInt(r.end_balance)}</td>
        <td class="num">${esc(r.unit_price_usd)}</td>
        <td class="num"><strong>${Number(r.amount_usd).toLocaleString("en-US", { minimumFractionDigits: 2 })}</strong></td>
      </tr>`;
    })
    .join("");

  // Tab 3: Packing List
  const packRows = data.packing_rows || [];
  document.getElementById("count-packing").textContent = String(packRows.length);
  document.getElementById("tbody-packing").innerHTML = packRows
    .map((r) => {
      const lotCls = r.lot_group.includes("B") ? "pill-warning" : "pill-info";
      return `<tr>
        <td>${r.is_first_in_pallet ? `<strong>Pallet No ${r.pallet_no}</strong>` : `<span class="muted-line">↳ Pallet ${r.pallet_no}</span>`}</td>
        <td><span class="pill ${lotCls}">${esc(r.lot_group)}</span></td>
        <td><strong>${esc(r.part_no)}</strong></td>
        <td><code>${esc(r.lot_no)}</code></td>
        <td class="num">${fmtInt(r.ctns)}</td>
        <td class="num">${fmtInt(r.total_pcs)}</td>
        <td class="num">${esc(r.nw_kg)}</td>
        <td class="num">${esc(r.gw_kg)}</td>
        <td>${esc(r.remark)}</td>
      </tr>`;
    })
    .join("");
}

function renderDownloadCenter(jobData) {
  downloadPanel.hidden = false;
  state.currentJobId = jobData.job_id;
  document.getElementById("download-title").textContent = `Trọn bộ chứng từ ${jobData.summary.invoice_base_no} (${jobData.pdf_pages} trang PDF đóng dấu Yokewin)`;
  document.getElementById("download-subtitle").textContent = `Mã phiên: ${jobData.job_id} · Đã tự động trừ lùi và lưu Sổ Cái Tồn PO cho ngày kế tiếp.`;

  const zipLink = document.getElementById("link-download-zip");
  zipLink.href = jobData.zip_url;
  zipLink.setAttribute("download", jobData.zip_filename);

  state.currentPdfUrl = jobData.pdf_preview_url;
  if (!pdfViewerWrap.hidden) {
    pdfIframe.src = state.currentPdfUrl;
  }

  const grid = document.getElementById("download-files-grid");
  grid.innerHTML = (jobData.files || [])
    .map(
      (f) => `<div class="file-item">
        <div>
          <div class="file-item-label">${esc(f.label)}</div>
          <div class="file-item-name">${esc(f.filename)}</div>
        </div>
        <div class="file-item-foot">
          <span class="file-size">${fmtBytes(f.size_bytes)}</span>
          <a class="file-dl-link" href="${esc(f.download_url)}" download="${esc(f.filename)}">Tải xuống</a>
        </div>
      </div>`
    )
    .join("");

  downloadPanel.scrollIntoView({ behavior: "smooth", block: "start" });
}

btnTogglePdf.addEventListener("click", () => {
  if (!state.currentPdfUrl) return;
  const willShow = pdfViewerWrap.hidden;
  pdfViewerWrap.hidden = !willShow;
  if (willShow) {
    pdfIframe.src = state.currentPdfUrl;
    btnTogglePdf.textContent = "Ẩn khung xem PDF";
  } else {
    btnTogglePdf.textContent = "Xem trực tiếp PDF đóng dấu";
  }
});

document.getElementById("btn-open-job-folder")?.addEventListener("click", async () => {
  if (!state.currentJobId) return;
  try {
    await fetch(`/api/jobs/${encodeURIComponent(state.currentJobId)}/open-folder`, { method: "POST" });
  } catch {
    // non-fatal
  }
});

// Preview Submit (Read-Only on PO Ledger)
form.addEventListener("submit", async (e) => {
  e.preventDefault();
  clearError();
  if (!validateRequiredInputs()) return;

  setBusy(true, "Đang đối chiếu số lượng Lịch giao – Kho và mô phỏng cắt PO FIFO trên Sổ Cái...");
  try {
    const fd = await buildGeneratorFormData();
    const res = await fetch("/api/preview", { method: "POST", body: fd });
    const data = await res.json();
    if (!res.ok || !data.ok) {
      showError(data);
      return;
    }
    renderPreviewTables(data);
    selectTab(document.getElementById("tab-parts"), false);
  } catch (err) {
    if (err?.errorCode === "FILE_CHANGED_ON_DISK") {
      showError({
        error_code: err.errorCode,
        message: err.message,
        fileName: err.fileName,
        onReselect: err.onReselect,
      });
    } else {
      showError({ error_code: "NETWORK", message: `Lỗi kết nối tới máy chủ ứng dụng: ${err.message}` });
    }
  } finally {
    setBusy(false);
  }
});

// Full Generation Click (Atomically Deducts Active PO Ledger on Success)
btnGenerate.addEventListener("click", async () => {
  clearError();
  if (!validateRequiredInputs()) return;

  setBusy(
    true,
    "Đang dựng bộ Excel (Tổng hợp, XNK, Khách hàng), trừ lùi Sổ Tồn PO, đóng dấu Yokewin qua WPS và xuất PDF (~15–25 giây)..."
  );
  try {
    const fd = await buildGeneratorFormData();
    const res = await fetch("/api/generate", { method: "POST", body: fd });
    const data = await res.json();
    if (!res.ok || !data.ok) {
      showError(data);
      return;
    }
    resetReconcileReport();
    renderPreviewTables(data);
    renderDownloadCenter(data);
    await Promise.all([loadPoLedger(), loadRecentJobs()]);
  } catch (err) {
    if (err?.errorCode === "FILE_CHANGED_ON_DISK") {
      showError({
        error_code: err.errorCode,
        message: err.message,
        fileName: err.fileName,
        onReselect: err.onReselect,
      });
    } else {
      showError({ error_code: "NETWORK", message: `Lỗi khi tạo bộ chứng từ: ${err.message}` });
    }
  } finally {
    setBusy(false);
  }
});

btnReset.addEventListener("click", () => {
  form.reset();
  inputDocDate.value = localTodayIso();
  state.warehouseLocal = null;
  state.scheduleLocal = null;
  state.warehouseDetail = null;
  state.scheduleDetail = null;
  state.currentPdfUrl = null;
  document.getElementById("wh-search-input").value = "";
  document.getElementById("sc-search-input").value = "";
  document.getElementById("slot-warehouse").classList.remove("has-file");
  document.getElementById("slot-schedule").classList.remove("has-file");
  document.getElementById("name-warehouse").textContent = "Chưa chọn file";
  document.getElementById("name-schedule").textContent = "Chưa chọn file (tùy chọn)";
  document.getElementById("meta-warehouse").hidden = true;
  document.getElementById("btn-clear-schedule").hidden = true;
  renderScheduleDatePills([]);
  clearError();
  downloadPanel.hidden = true;
  pdfViewerWrap.hidden = true;
  pdfIframe.removeAttribute("src");
  btnTogglePdf.textContent = "Xem trực tiếp PDF đóng dấu";
  summaryPanel.hidden = true;
  emptyState.hidden = false;
  renderPoSlotCard();
});

// ============================================================================
// Task Mode Switcher & Task 2: List Chứng Từ & BBGN (Khi có xe)
// ============================================================================
function showLctError(msg, code = "") {
  listCtErrorBox.textContent = code ? `[${code}] ${msg}` : msg;
  listCtErrorBox.hidden = false;
}

function clearLctError() {
  listCtErrorBox.hidden = true;
  listCtErrorBox.textContent = "";
  inputTruckInfo.removeAttribute("aria-invalid");
  selectListCtJob.removeAttribute("aria-invalid");
  fileListCtSource.removeAttribute("aria-invalid");
  lctMultiTruckRows?.querySelectorAll("[aria-invalid]").forEach((el) => el.removeAttribute("aria-invalid"));
}

function parsePalletSpecJs(rawSpec) {
  const cleaned = String(rawSpec ?? "").trim();
  if (!cleaned) {
    return { pallets: [], error: "" };
  }
  let normalized = cleaned.replace(/\b(?:pallets?|pl|p)\s*(?=\d)/gi, "");
  normalized = normalized.replace(/\s*(\.\.|[-–—~])\s*/g, "$1");
  const tokens = normalized.trim().split(/[\s+,;/]+/).filter(Boolean);
  const seen = new Set();
  for (const tok of tokens) {
    if (/^\d+$/.test(tok)) {
      const n = Number(tok);
      if (n <= 0) return { pallets: [], error: `Số Pallet '${tok}' phải > 0` };
      if (seen.has(n)) return { pallets: [], error: `Trùng Pallet ${n}` };
      seen.add(n);
      continue;
    }
    const m = tok.match(/^(\d+)(?:\.\.|[-–—~])(\d+)$/);
    if (!m) {
      return { pallets: [], error: `Ký hiệu '${tok}' không hợp lệ` };
    }
    const start = Number(m[1]);
    const end = Number(m[2]);
    if (start <= 0 || end <= 0 || start > end) {
      return { pallets: [], error: `Khoảng '${tok}' không hợp lệ` };
    }
    if (end - start > 500) {
      return { pallets: [], error: `Khoảng '${tok}' quá lớn` };
    }
    for (let n = start; n <= end; n += 1) {
      if (seen.has(n)) return { pallets: [], error: `Trùng Pallet ${n}` };
      seen.add(n);
    }
  }
  return { pallets: Array.from(seen).sort((a, b) => a - b), error: "" };
}

function formatCompactPalletRanges(nums) {
  const sorted = Array.from(new Set((nums || []).map(Number).filter((n) => Number.isInteger(n) && n > 0))).sort(
    (a, b) => a - b
  );
  if (!sorted.length) return "";
  const parts = [];
  let runStart = sorted[0];
  let prev = sorted[0];
  for (let i = 1; i < sorted.length; i += 1) {
    const cur = sorted[i];
    if (cur === prev + 1) {
      prev = cur;
    } else {
      parts.push(runStart === prev ? `${runStart}` : runStart + 1 === prev ? `${runStart}, ${prev}` : `${runStart}-${prev}`);
      runStart = cur;
      prev = cur;
    }
  }
  parts.push(runStart === prev ? `${runStart}` : runStart + 1 === prev ? `${runStart}, ${prev}` : `${runStart}-${prev}`);
  return parts.join(", ");
}

function cleanDriverCandidateJs(raw) {
  let s = String(raw || "")
    .replace(/[:\\/?*[\]']+/g, " ")
    .replace(/\([^)]*\)/g, " ")
    .replace(/\s+/g, " ")
    .replace(/^[-–—.,;:/\s]+|[-–—.,;:/\s]+$/g, "");
  if (!s) return "";
  if (s.length <= 12) return s;
  const words = s.split(" ");
  const last = words[words.length - 1];
  return last && last.length <= 12 ? last : s.slice(0, 12).trim();
}

function extractDriverShortNameJs(truckInfo, fallbackIdx = 1) {
  const text = String(truckInfo || "").trim();
  if (!text) return `Xe ${fallbackIdx}`;
  const hon = text.match(/\b(?:Mr|Mrs|Ms|Miss|Anh|Chị|Chi|Bác|Bac|Chú|Chu)\.?\s+(.+)$/i);
  if (hon) {
    const c = cleanDriverCandidateJs(hon[1]);
    if (c) return c;
  }
  const withoutPlate = text
    .replace(/^\s*\d{2}[A-Z]{1,2}\d?(?:[-.\s]+\d{3,5})(?:[.\s]+\d{2})?\b[-–—:;/,\s]*/i, "")
    .trim();
  if (withoutPlate && withoutPlate !== text) {
    const c = cleanDriverCandidateJs(withoutPlate);
    if (c) return c;
  }
  return cleanDriverCandidateJs(text) || `Xe ${fallbackIdx}`;
}

function resolveUniqueDriverNamesJs(truckInfos) {
  const raw = truckInfos.map((info, i) => extractDriverShortNameJs(info, i + 1));
  const counts = new Map();
  for (const r of raw) {
    const k = r.toLowerCase();
    counts.set(k, (counts.get(k) || 0) + 1);
  }
  const occ = new Map();
  const used = new Set();
  return raw.map((name) => {
    const k = name.toLowerCase();
    if (counts.get(k) === 1 && !used.has(k)) {
      used.add(k);
      return name;
    }
    let n = (occ.get(k) || 0) + 1;
    occ.set(k, n);
    const base = name.slice(0, 10).trimEnd();
    let cand = `${base} ${n}`;
    while (used.has(cand.toLowerCase())) {
      n += 1;
      cand = `${base} ${n}`;
    }
    used.add(cand.toLowerCase());
    return cand;
  });
}

function ensureTruckRowsCapacity(count) {
  while (state.lctTruckRows.length < count) {
    state.lctTruckRows.push({ truck_info: "", pallets: "" });
  }
}

function setLctTruckCount(rawCount, { skipInspect = false } = {}) {
  const next = Math.max(1, Math.min(10, Number(rawCount) || 1));
  const prev = state.lctTruckCount;
  if (prev === 1 && next >= 2) {
    ensureTruckRowsCapacity(next);
    const singleVal = inputTruckInfo.value.trim();
    if (singleVal && !/^\d+\s+xe:/i.test(singleVal) && !state.lctTruckRows[0].truck_info.trim()) {
      state.lctTruckRows[0].truck_info = inputTruckInfo.value;
    }
  } else {
    ensureTruckRowsCapacity(next);
  }
  state.lctTruckCount = next;
  if (state.lctActiveTruckIndex >= next) {
    state.lctActiveTruckIndex = Math.max(0, next - 1);
  }

  if (selectLctTruckCount) {
    if (!selectLctTruckCount.querySelector(`option[value="${next}"]`)) {
      const opt = document.createElement("option");
      opt.value = String(next);
      opt.textContent = `${next} xe`;
      selectLctTruckCount.appendChild(opt);
    }
    selectLctTruckCount.value = String(next);
  }
  document.querySelectorAll("#lct-truck-count-pills .lct-count-pill").forEach((btn) => {
    const active = Number(btn.dataset.truckCount) === next;
    btn.classList.toggle("is-active", active);
    btn.setAttribute("aria-pressed", String(active));
  });

  const isMulti = next >= 2;
  if (lctSingleTruckWrap) lctSingleTruckWrap.hidden = isMulti;
  if (lctMultiTruckWrap) lctMultiTruckWrap.hidden = !isMulti;
  inputTruckInfo.required = !isMulti;

  if (isMulti) {
    renderLctMultiTruckRows();
    refreshLctPalletCoverageUi();
    if (!skipInspect && !state.lctSourcePallets) {
      inspectCurrentLctSourcePallets({ applySavedTrucks: false });
    }
  }
}

function setActiveLctTruckIndex(idx) {
  const clamped = Math.max(0, Math.min(state.lctTruckCount - 1, Number(idx) || 0));
  state.lctActiveTruckIndex = clamped;
  lctMultiTruckRows?.querySelectorAll(".lct-truck-row-card").forEach((card) => {
    card.classList.toggle("is-focused-truck", Number(card.dataset.truckIdx) === clamped);
  });
  refreshLctPalletCoverageUi();
}

function fillRemainingPalletsForTruck(targetIdx) {
  const srcInfo = state.lctSourcePallets;
  if (!srcInfo?.pallets?.length) {
    showLctError("Chưa đọc được danh sách Pallet từ file gốc. Hãy chọn lô tờ khai hoặc file Excel nguồn trước.");
    return;
  }
  clearLctError();
  const allPallets = srcInfo.pallets.map((p) => p.pallet_no);
  const usedByOthers = new Set();
  for (let i = 0; i < state.lctTruckCount; i += 1) {
    if (i === targetIdx) continue;
    const parsed = parsePalletSpecJs(state.lctTruckRows[i]?.pallets || "");
    for (const p of parsed.pallets) usedByOthers.add(p);
  }
  const remaining = allPallets.filter((p) => !usedByOthers.has(p));
  const formatted = formatCompactPalletRanges(remaining);
  state.lctTruckRows[targetIdx].pallets = formatted;
  const inp = lctMultiTruckRows?.querySelector(`.lct-truck-pallets-input[data-truck-idx="${targetIdx}"]`);
  if (inp) {
    inp.value = formatted;
    inp.removeAttribute("aria-invalid");
  }
  setActiveLctTruckIndex(targetIdx);
}

function togglePalletChipForActiveTruck(palletNo) {
  const activeIdx = Math.max(0, Math.min(state.lctTruckCount - 1, state.lctActiveTruckIndex));
  clearLctError();
  const activeParsed = parsePalletSpecJs(state.lctTruckRows[activeIdx]?.pallets || "");
  const hasInActive = activeParsed.pallets.includes(palletNo);

  for (let i = 0; i < state.lctTruckCount; i += 1) {
    const parsed = parsePalletSpecJs(state.lctTruckRows[i]?.pallets || "");
    if (parsed.error) {
      if (i === activeIdx) {
        showLctError(`Xe ${i + 1}: ${parsed.error}. Hãy sửa ô Pallet trước khi bấm chọn nhanh.`);
        return;
      }
      continue;
    }
    let nextList = parsed.pallets;
    if (i === activeIdx) {
      nextList = hasInActive ? nextList.filter((p) => p !== palletNo) : [...nextList, palletNo];
    } else if (!hasInActive && nextList.includes(palletNo)) {
      nextList = nextList.filter((p) => p !== palletNo);
    } else {
      continue;
    }
    const formatted = formatCompactPalletRanges(nextList);
    state.lctTruckRows[i].pallets = formatted;
    const inp = lctMultiTruckRows?.querySelector(`.lct-truck-pallets-input[data-truck-idx="${i}"]`);
    if (inp) inp.value = formatted;
  }
  refreshLctPalletCoverageUi();
}

function renderLctMultiTruckRows() {
  if (!lctMultiTruckRows) return;
  const count = state.lctTruckCount;
  ensureTruckRowsCapacity(count);
  const activeRows = state.lctTruckRows.slice(0, count);
  const drvNames = resolveUniqueDriverNamesJs(activeRows.map((r) => r.truck_info));

  const placeholders = [
    "VD: 99H-04800     Mr Dũng",
    "VD: 99H-18761     Mr Huy",
    "VD: 99E-01279     Mr Từ",
    "VD: 99H-16017     Mr Đức",
  ];
  const palPlaceholders = [
    "VD: 2, 6-10, 14-21",
    "VD: 13+5+3+1+4+11+12",
    "VD: 1-7",
    "VD: 8-14",
  ];

  lctMultiTruckRows.innerHTML = activeRows
    .map((row, idx) => {
      const isFocused = idx === state.lctActiveTruckIndex;
      const removeBtn =
        count > 2
          ? `<button type="button" class="btn-xs btn-remove-truck-row" data-truck-idx="${idx}" title="Bớt xe này">Xóa</button>`
          : "";
      return `<div class="lct-truck-row-card ${isFocused ? "is-focused-truck" : ""}" data-truck-idx="${idx}">
        <div class="lct-truck-row-head">
          <div class="lct-truck-row-title-group">
            <span class="lct-truck-index-badge">Xe ${idx + 1}</span>
            <span class="lct-truck-sheet-tag" data-sheet-tag="${idx}">Sheet: ... ${esc(drvNames[idx])}</span>
          </div>
          <div class="lct-truck-row-actions">
            <button type="button" class="btn-xs btn-fill-remaining-pallets" data-truck-idx="${idx}" title="Tự động điền tất cả các Pallet chưa gán cho xe khác vào Xe ${idx + 1}">
              Điền Pallet còn lại
            </button>
            ${removeBtn}
          </div>
        </div>
        <div class="lct-truck-row-fields">
          <div>
            <label class="lct-truck-field-label" for="input-lct-truck-plate-${idx}">
              <span>Biển số xe &amp; tên lái xe (Xe ${idx + 1}) <span class="req" aria-hidden="true">*</span></span>
            </label>
            <input
              type="text"
              id="input-lct-truck-plate-${idx}"
              class="lct-truck-plate-input"
              data-truck-idx="${idx}"
              value="${esc(row.truck_info)}"
              placeholder="${esc(placeholders[idx % placeholders.length])}"
              autocomplete="off"
              spellcheck="false"
            >
          </div>
          <div>
            <label class="lct-truck-field-label" for="input-lct-truck-pallets-${idx}">
              <span>Số Pallet của Xe ${idx + 1} <span class="req" aria-hidden="true">*</span></span>
              <span class="lct-truck-pallet-count" data-pallet-count="${idx}">0 Pallet</span>
            </label>
            <input
              type="text"
              id="input-lct-truck-pallets-${idx}"
              class="lct-truck-pallets-input"
              data-truck-idx="${idx}"
              value="${esc(row.pallets)}"
              placeholder="${esc(palPlaceholders[idx % palPlaceholders.length])}"
              autocomplete="off"
              spellcheck="false"
            >
          </div>
        </div>
      </div>`;
    })
    .join("");

  lctMultiTruckRows.querySelectorAll(".lct-truck-plate-input").forEach((inp) => {
    const idx = Number(inp.dataset.truckIdx);
    inp.addEventListener("focus", () => setActiveLctTruckIndex(idx));
    inp.addEventListener("input", () => {
      state.lctTruckRows[idx].truck_info = inp.value;
      inp.removeAttribute("aria-invalid");
      refreshLctPalletCoverageUi();
    });
  });

  lctMultiTruckRows.querySelectorAll(".lct-truck-pallets-input").forEach((inp) => {
    const idx = Number(inp.dataset.truckIdx);
    inp.addEventListener("focus", () => setActiveLctTruckIndex(idx));
    inp.addEventListener("input", () => {
      state.lctTruckRows[idx].pallets = inp.value;
      inp.removeAttribute("aria-invalid");
      refreshLctPalletCoverageUi();
    });
  });

  lctMultiTruckRows.querySelectorAll(".btn-fill-remaining-pallets").forEach((btn) => {
    btn.addEventListener("click", () => fillRemainingPalletsForTruck(Number(btn.dataset.truckIdx)));
  });

  lctMultiTruckRows.querySelectorAll(".btn-remove-truck-row").forEach((btn) => {
    btn.addEventListener("click", () => {
      const rmIdx = Number(btn.dataset.truckIdx);
      if (state.lctTruckCount <= 2) return;
      state.lctTruckRows.splice(rmIdx, 1);
      setLctTruckCount(state.lctTruckCount - 1, { skipInspect: true });
    });
  });
}

function refreshLctPalletCoverageUi() {
  if (!lctMultiTruckWrap || state.lctTruckCount < 2) return;
  const count = state.lctTruckCount;
  const activeRows = state.lctTruckRows.slice(0, count);
  const drvNames = resolveUniqueDriverNamesJs(activeRows.map((r) => r.truck_info));

  const parsedPerTruck = activeRows.map((r) => parsePalletSpecJs(r.pallets));
  const ownersByPallet = new Map();
  let firstSyntaxErr = "";

  parsedPerTruck.forEach((res, idx) => {
    const tagEl = lctMultiTruckRows?.querySelector(`[data-sheet-tag="${idx}"]`);
    if (tagEl) tagEl.textContent = `Sheet: ... ${drvNames[idx]}`;
    const cntEl = lctMultiTruckRows?.querySelector(`[data-pallet-count="${idx}"]`);
    if (cntEl) {
      if (res.error) {
        cntEl.textContent = res.error;
        cntEl.style.color = "var(--danger)";
        if (!firstSyntaxErr) firstSyntaxErr = `Xe ${idx + 1}: ${res.error}`;
      } else {
        cntEl.textContent = `${res.pallets.length} Pallet`;
        cntEl.style.color = res.pallets.length > 0 ? "var(--accent)" : "var(--ink-muted)";
      }
    }
    for (const p of res.pallets) {
      if (!ownersByPallet.has(p)) ownersByPallet.set(p, []);
      ownersByPallet.get(p).push(idx);
    }
  });

  const activeLabel = `Xe ${state.lctActiveTruckIndex + 1} (${drvNames[state.lctActiveTruckIndex]})`;
  if (lctActiveTruckChipHint) {
    lctActiveTruckChipHint.innerHTML = `Bấm vào ô Pallet để gán / bỏ gán nhanh cho <strong>${esc(activeLabel)}</strong>:`;
  }

  const src = state.lctSourcePallets;
  if (!src || !Array.isArray(src.pallets) || !src.pallets.length) {
    if (lctPalletSourceInfo) {
      lctPalletSourceInfo.textContent =
        state.lctSourceMode === "upload" && !state.lctSourceLocal && !fileListCtSource.files?.length
          ? "Hãy chọn file Excel nguồn ở trên để hiển thị danh sách Pallet của lô hàng."
          : "Nhập số Pallet cho từng xe (VD: 2, 6-10, 14-21 hoặc 13+5+3+1).";
    }
    if (lctPalletCoverageBadge) {
      lctPalletCoverageBadge.className = firstSyntaxErr ? "pill pill-danger" : "pill pill-neutral";
      lctPalletCoverageBadge.textContent = firstSyntaxErr || `Đã nhập ${ownersByPallet.size} Pallet`;
    }
    if (lctPalletChipsWrap) lctPalletChipsWrap.hidden = true;
    return;
  }

  const srcNums = src.pallets.map((p) => p.pallet_no);
  const srcSet = new Set(srcNums);
  const minP = srcNums[0];
  const maxP = srcNums[srcNums.length - 1];
  if (lctPalletSourceInfo) {
    lctPalletSourceInfo.textContent = `File gốc: ${src.total_pallets} Pallet (P${minP} → P${maxP}) · ${fmtInt(src.total_ctns)} thùng`;
  }

  const duplicates = [];
  const unknown = [];
  for (const [p, owners] of ownersByPallet.entries()) {
    if (owners.length > 1) duplicates.push(p);
    if (!srcSet.has(p)) unknown.push(p);
  }
  const missing = srcNums.filter((p) => !ownersByPallet.has(p));

  if (lctPalletCoverageBadge) {
    if (firstSyntaxErr) {
      lctPalletCoverageBadge.className = "pill pill-danger";
      lctPalletCoverageBadge.textContent = firstSyntaxErr;
    } else if (duplicates.length) {
      lctPalletCoverageBadge.className = "pill pill-danger";
      lctPalletCoverageBadge.textContent = `Trùng Pallet: ${formatCompactPalletRanges(duplicates)}`;
    } else if (unknown.length) {
      lctPalletCoverageBadge.className = "pill pill-danger";
      lctPalletCoverageBadge.textContent = `Ngoài lô: ${formatCompactPalletRanges(unknown)}`;
    } else if (missing.length) {
      lctPalletCoverageBadge.className = "pill pill-warning";
      lctPalletCoverageBadge.textContent = `Chưa gán ${missing.length}P: ${formatCompactPalletRanges(missing)}`;
    } else {
      lctPalletCoverageBadge.className = "pill pill-success";
      lctPalletCoverageBadge.textContent = `Đã chia đủ ${src.total_pallets}/${src.total_pallets} Pallet`;
    }
  }

  if (lctPalletChipsWrap && lctPalletChipsGrid) {
    lctPalletChipsWrap.hidden = false;
    lctPalletChipsGrid.innerHTML = src.pallets
      .map((pObj) => {
        const pNo = pObj.pallet_no;
        const owners = ownersByPallet.get(pNo) || [];
        let cls = "lct-pallet-chip";
        let ownerLabel = "";
        if (owners.length > 1) {
          cls += " is-duplicate";
          ownerLabel = " · Trùng";
        } else if (owners.length === 1) {
          const oIdx = owners[0];
          cls += oIdx === state.lctActiveTruckIndex ? " is-active-truck" : " is-other-truck";
          ownerLabel = ` · ${drvNames[oIdx]}`;
        }
        const tip = `Pallet ${pNo}: ${pObj.ctns} thùng (${(pObj.parts || []).join(", ")})`;
        return `<button type="button" class="${cls}" data-chip-pallet="${pNo}" title="${esc(tip)}">P${pNo}${esc(ownerLabel)}</button>`;
      })
      .join("");
    lctPalletChipsGrid.querySelectorAll(".lct-pallet-chip").forEach((chip) => {
      chip.addEventListener("click", () => togglePalletChipForActiveTruck(Number(chip.dataset.chipPallet)));
    });
  }
}

function applySavedTruckAssignmentsToUi(trucksArr) {
  if (!Array.isArray(trucksArr) || !trucksArr.length) return false;
  if (trucksArr.length >= 2) {
    state.lctTruckRows = trucksArr.map((t) => ({
      truck_info: t.truck_info || "",
      pallets: Array.isArray(t.pallets) ? formatCompactPalletRanges(t.pallets) : String(t.pallets || ""),
    }));
    setLctTruckCount(trucksArr.length, { skipInspect: true });
    return true;
  }
  if (trucksArr.length === 1 && trucksArr[0]?.truck_info) {
    inputTruckInfo.value = trucksArr[0].truck_info;
    setLctTruckCount(1, { skipInspect: true });
    return true;
  }
  return false;
}

async function inspectCurrentLctSourcePallets({ applySavedTrucks = false } = {}) {
  const seq = ++state.lctInspectSeq;
  const fd = new FormData();
  if (state.lctSourceMode === "job") {
    if (!selectListCtJob.value) {
      state.lctSourcePallets = null;
      refreshLctPalletCoverageUi();
      return;
    }
    fd.append("job_id", selectListCtJob.value);
  } else if (state.lctSourceLocal) {
    fd.append("file_token", state.lctSourceLocal.token);
  } else if (fileListCtSource.files?.[0]) {
    try {
      fd.append(
        "file",
        await materializeUploadFile(fileListCtSource.files[0], "File Excel nguồn List chứng từ", triggerLctSourcePicker)
      );
    } catch (err) {
      if (seq === state.lctInspectSeq) {
        state.lctSourcePallets = null;
        refreshLctPalletCoverageUi();
        showLctError(err.message, err.errorCode || "");
      }
      return;
    }
  } else {
    state.lctSourcePallets = null;
    refreshLctPalletCoverageUi();
    return;
  }

  try {
    const res = await fetch("/api/list-chung-tu/inspect-pallets", { method: "POST", body: fd });
    const data = await res.json();
    if (seq !== state.lctInspectSeq) return;
    if (!res.ok || !data.ok) {
      state.lctSourcePallets = null;
      refreshLctPalletCoverageUi();
      return;
    }
    state.lctSourcePallets = data;
    if (applySavedTrucks) {
      if (data.saved_trucks?.length >= 2) {
        applySavedTruckAssignmentsToUi(data.saved_trucks);
      } else if (data.detected_trucks?.length >= 2) {
        applySavedTruckAssignmentsToUi(data.detected_trucks);
      } else if (data.mode === "upload" && data.detected_trucks?.length === 1 && !inputTruckInfo.value.trim()) {
        inputTruckInfo.value = data.detected_trucks[0].truck_info;
      }
    }
    refreshLctPalletCoverageUi();
  } catch {
    if (seq === state.lctInspectSeq) {
      state.lctSourcePallets = null;
      refreshLctPalletCoverageUi();
    }
  }
}

async function triggerLctSourcePicker() {
  if (state.nativeFileDialog) {
    const picked = await pickDesktopExcelFile("list_ct");
    if (picked) {
      if (!picked.cancelled && !picked.error) {
        fileListCtSource.value = "";
        state.lctSourceLocal = { token: picked.token, name: picked.name, size: picked.size };
        handleLctSourceFileUpdated();
      } else if (picked.error) {
        showLctError(picked.error, "MISSING_SOURCE");
      }
      return;
    }
  }
  fileListCtSource.value = "";
  fileListCtSource.click();
}

function handleLctSourceFileUpdated() {
  clearLctError();
  listCtResultBox.hidden = true;
  const f = fileListCtSource.files?.[0] || null;
  if (f) state.lctSourceLocal = null;
  const localSrc = f ? null : state.lctSourceLocal;
  if (f || localSrc) {
    const dispName = localSrc ? localSrc.name : f.name;
    const dispSize = localSrc ? localSrc.size : f.size;
    nameListCtSource.textContent = `Đã chọn: ${dispName} (${fmtBytes(dispSize)})`;
    nameListCtSource.hidden = false;
    if (btnClearLctSource) btnClearLctSource.hidden = false;
    fileListCtSource.required = false;
    inspectCurrentLctSourcePallets({ applySavedTrucks: true });
  } else {
    nameListCtSource.textContent = "";
    nameListCtSource.hidden = true;
    if (btnClearLctSource) btnClearLctSource.hidden = true;
    fileListCtSource.required = state.lctSourceMode === "upload";
    state.lctSourcePallets = null;
    refreshLctPalletCoverageUi();
  }
}

function setLctBusy(busy, message = "") {
  state.lctBusy = busy;
  btnGenerateListCt.disabled = busy;
  if (busy) {
    listCtStatusText.textContent = message;
    listCtProgress.removeAttribute("value");
    listCtStatusBox.hidden = false;
  } else {
    listCtStatusBox.hidden = true;
  }
}

function triggerBrowserDownload(url, filename) {
  if (!url) return;
  const a = document.createElement("a");
  a.href = url;
  if (filename) a.setAttribute("download", filename);
  a.rel = "noopener";
  a.style.display = "none";
  document.body.appendChild(a);
  a.click();
  a.remove();
}

function setLctSourceMode(mode, { userInitiated = false } = {}) {
  const prev = state.lctSourceMode;
  const next = mode === "upload" ? "upload" : "job";
  state.lctSourceMode = next;
  if (userInitiated) state.lctSourceModeTouched = true;
  radioLctJob.checked = next === "job";
  radioLctUpload.checked = next === "upload";
  radioLctJob.closest(".source-mode-pill")?.classList.toggle("is-active", next === "job");
  radioLctUpload.closest(".source-mode-pill")?.classList.toggle("is-active", next === "upload");
  lctSourceJobWrap.hidden = next !== "job";
  lctSourceUploadWrap.hidden = next !== "upload";
  selectListCtJob.required = next === "job";
  fileListCtSource.required = next === "upload" && !state.lctSourceLocal && !fileListCtSource.files?.length;
  clearLctError();
  if (prev !== next || userInitiated) {
    listCtResultBox.hidden = true;
    state.lctSourcePallets = null;
    inspectCurrentLctSourcePallets({ applySavedTrucks: false });
  }
}

function syncSelectedLctJob({ prefillInput = false } = {}) {
  const jobId = selectListCtJob.value;
  const changedJob = jobId !== state.lctSelectedJobId;
  const job = state.recentJobs.find((j) => j.job_id === jobId) || null;
  if (job?.list_chung_tu_truck_info) {
    lctJobTruckNote.textContent = `Lô này đã từng xuất với xe: ${job.list_chung_tu_truck_info} (có thể sửa và xuất lại).`;
    lctJobTruckNote.hidden = false;
    if (prefillInput) {
      if (Array.isArray(job.list_chung_tu_trucks) && job.list_chung_tu_trucks.length >= 2) {
        applySavedTruckAssignmentsToUi(job.list_chung_tu_trucks);
      } else {
        inputTruckInfo.value = job.list_chung_tu_truck_info;
        if (state.lctTruckCount > 1 && changedJob) {
          setLctTruckCount(1, { skipInspect: true });
        }
      }
    }
  } else {
    lctJobTruckNote.textContent = "";
    lctJobTruckNote.hidden = true;
    if (prefillInput) {
      inputTruckInfo.value = "";
    }
  }
  state.lctSelectedJobId = jobId || null;
  if (state.lctSourceMode === "job" && (changedJob || !state.lctSourcePallets)) {
    inspectCurrentLctSourcePallets({ applySavedTrucks: false });
  }
}

function renderListCtJobOptions(forceJobId = null) {
  const jobs = state.recentJobs || [];
  if (!jobs.length) {
    selectListCtJob.innerHTML = `<option value="">— Chưa có lô tờ khai nào —</option>`;
    selectListCtJob.disabled = true;
    lctNoJobsHint.hidden = false;
    lctJobTruckNote.hidden = true;
    state.lctSelectedJobId = null;
    if (!state.lctSourceModeTouched && state.lctSourceMode !== "upload") {
      setLctSourceMode("upload", { userInitiated: false });
    }
    return;
  }

  selectListCtJob.disabled = false;
  lctNoJobsHint.hidden = true;
  const prevId = forceJobId || state.lctSelectedJobId || selectListCtJob.value;
  selectListCtJob.innerHTML = jobs
    .map((j) => {
      const label = `${j.summary.invoice_base_no} · Ngày ${j.summary.delivery_date}`;
      return `<option value="${esc(j.job_id)}">${esc(label)}</option>`;
    })
    .join("");

  const hasTarget = prevId && jobs.some((j) => j.job_id === prevId);
  const chosenId = hasTarget ? prevId : jobs[0].job_id;
  selectListCtJob.value = chosenId;

  const isFirstSelection = state.lctSelectedJobId === null;
  const changedJob = Boolean(forceJobId) || chosenId !== state.lctSelectedJobId;
  syncSelectedLctJob({
    prefillInput: Boolean(forceJobId) || (isFirstSelection && !inputTruckInfo.value.trim()) || (changedJob && !inputTruckInfo.value.trim()),
  });

  if (!state.lctSourceModeTouched && state.lctSourceMode !== "job") {
    setLctSourceMode("job", { userInitiated: false });
  }
}

function setTaskMode(mode, { jobId = null, focusTruck = false, scroll = false } = {}) {
  const isListCt = mode === "list-ct";
  state.activeTaskMode = isListCt ? "list-ct" : "declaration";
  btnModeDeclaration.classList.toggle("is-active", !isListCt);
  btnModeDeclaration.setAttribute("aria-pressed", String(!isListCt));
  btnModeListCt.classList.toggle("is-active", isListCt);
  btnModeListCt.setAttribute("aria-pressed", String(isListCt));
  taskPanelDeclaration.hidden = isListCt;
  taskPanelListCt.hidden = !isListCt;

  if (isListCt) {
    if (jobId) {
      setLctSourceMode("job", { userInitiated: true });
      renderListCtJobOptions(jobId);
      clearLctError();
    } else if (!state.lctSourceModeTouched) {
      setLctSourceMode(state.recentJobs.length > 0 ? "job" : "upload", { userInitiated: false });
    }
    if (scroll) {
      taskPanelListCt.scrollIntoView({ behavior: "smooth", block: "start" });
    }
    if (!state.lctSourcePallets) {
      inspectCurrentLctSourcePallets({ applySavedTrucks: false });
    }
    if (focusTruck) {
      if (state.lctTruckCount >= 2) {
        const firstPlate = lctMultiTruckRows?.querySelector(".lct-truck-plate-input");
        firstPlate?.focus();
      } else {
        inputTruckInfo.focus();
        if (inputTruckInfo.value) inputTruckInfo.select();
      }
    }
  }
}

document.querySelectorAll("#lct-truck-count-pills .lct-count-pill").forEach((btn) => {
  btn.addEventListener("click", () => {
    clearLctError();
    setLctTruckCount(Number(btn.dataset.truckCount));
  });
});
selectLctTruckCount?.addEventListener("change", () => {
  clearLctError();
  setLctTruckCount(Number(selectLctTruckCount.value));
});
btnLctAddTruck?.addEventListener("click", () => {
  clearLctError();
  setLctTruckCount(Math.min(10, state.lctTruckCount + 1));
});
btnPickLctSource?.addEventListener("click", triggerLctSourcePicker);
btnClearLctSource?.addEventListener("click", () => {
  state.lctSourceLocal = null;
  fileListCtSource.value = "";
  handleLctSourceFileUpdated();
});

btnModeDeclaration.addEventListener("click", () => setTaskMode("declaration"));
btnModeListCt.addEventListener("click", () => setTaskMode("list-ct"));
radioLctJob.addEventListener("change", () => {
  if (radioLctJob.checked) setLctSourceMode("job", { userInitiated: true });
});
radioLctUpload.addEventListener("change", () => {
  if (radioLctUpload.checked) setLctSourceMode("upload", { userInitiated: true });
});
selectListCtJob.addEventListener("change", () => {
  clearLctError();
  listCtResultBox.hidden = true;
  syncSelectedLctJob({ prefillInput: true });
});
fileListCtSource.addEventListener("change", () => {
  state.lctSourceLocal = null;
  handleLctSourceFileUpdated();
});
inputTruckInfo.addEventListener("input", () => {
  if (inputTruckInfo.hasAttribute("aria-invalid") && inputTruckInfo.value.trim()) {
    inputTruckInfo.removeAttribute("aria-invalid");
    if (!listCtErrorBox.hidden) listCtErrorBox.hidden = true;
  }
});

btnGotoListCtCurrent?.addEventListener("click", () => {
  if (!state.currentJobId) return;
  setTaskMode("list-ct", { jobId: state.currentJobId, focusTruck: true, scroll: true });
});

btnLctOpenFolder.addEventListener("click", () => {
  if (!state.lctLastJobId) return;
  fetch(`/api/jobs/${encodeURIComponent(state.lctLastJobId)}/open-folder`, { method: "POST" }).catch(() => {});
});

listCtForm.addEventListener("submit", async (e) => {
  e.preventDefault();
  if (state.lctBusy) return;
  clearLctError();

  if (state.lctSourceMode === "job") {
    if (!selectListCtJob.value) {
      showLctError("Vui lòng chọn lô tờ khai đã tạo trên App hoặc chuyển sang tải file Excel từ máy lên.");
      selectListCtJob.setAttribute("aria-invalid", "true");
      selectListCtJob.focus();
      return;
    }
  } else if (!state.lctSourceLocal && !fileListCtSource.files?.length) {
    showLctError("Vui lòng chọn file Excel nguồn (.xlsx / .xlsm).");
    fileListCtSource.setAttribute("aria-invalid", "true");
    (btnPickLctSource || fileListCtSource).focus();
    return;
  }

  const isMulti = state.lctTruckCount >= 2;
  const truckRaw = inputTruckInfo.value;
  let trucksPayload = null;

  if (!isMulti) {
    if (!truckRaw.trim()) {
      showLctError("Vui lòng nhập hoặc dán biển số xe và tên lái xe (VD: 99F-00966     Mr Huy).");
      inputTruckInfo.setAttribute("aria-invalid", "true");
      inputTruckInfo.focus();
      return;
    }
  } else {
    trucksPayload = [];
    for (let i = 0; i < state.lctTruckCount; i += 1) {
      const row = state.lctTruckRows[i] || { truck_info: "", pallets: "" };
      const plateInp = lctMultiTruckRows?.querySelector(`.lct-truck-plate-input[data-truck-idx="${i}"]`);
      const palInp = lctMultiTruckRows?.querySelector(`.lct-truck-pallets-input[data-truck-idx="${i}"]`);
      if (!String(row.truck_info || "").trim()) {
        showLctError(`Vui lòng nhập biển số xe và tên lái xe cho Xe ${i + 1}.`);
        plateInp?.setAttribute("aria-invalid", "true");
        plateInp?.focus();
        return;
      }
      if (!String(row.pallets || "").trim()) {
        showLctError(`Vui lòng nhập hoặc chọn số Pallet cho Xe ${i + 1}.`);
        palInp?.setAttribute("aria-invalid", "true");
        palInp?.focus();
        return;
      }
      const parsed = parsePalletSpecJs(row.pallets);
      if (parsed.error) {
        showLctError(`Xe ${i + 1}: ${parsed.error}.`);
        palInp?.setAttribute("aria-invalid", "true");
        palInp?.focus();
        return;
      }
      trucksPayload.push({
        truck_info: row.truck_info.trim(),
        pallets: row.pallets.trim(),
      });
    }
  }

  listCtResultBox.hidden = true;
  setLctBusy(
    true,
    isMulti
      ? `Đang tách ${state.lctTruckCount} bộ sheet theo tên lái xe, sắp xếp A→Z, đóng khung, gạch chéo phôi in và tính lại công thức qua Excel...`
      : "Đang điền số xe, xóa sheet tờ khai, sắp xếp A→Z, đóng khung, gạch chéo phôi in và tính lại công thức qua Excel..."
  );
  try {
    const fd = new FormData();
    if (isMulti) {
      fd.append("trucks_json", JSON.stringify(trucksPayload));
    } else {
      fd.append("truck_info", truckRaw.trim());
    }
    if (state.lctSourceMode === "upload") {
      if (state.lctSourceLocal) {
        fd.append("file_token", state.lctSourceLocal.token);
      } else {
        fd.append(
          "file",
          await materializeUploadFile(
            fileListCtSource.files[0],
            "File Excel nguồn List chứng từ",
            triggerLctSourcePicker
          )
        );
      }
    } else {
      fd.append("job_id", selectListCtJob.value);
    }

    const res = await fetch("/api/list-chung-tu/generate", { method: "POST", body: fd });
    const data = await res.json();
    if (!res.ok || !data.ok) {
      showLctError(data.message || "Không thể xuất file List chứng từ & BBGN.", data.error_code || "");
      return;
    }

    lctResultFilename.textContent = data.filename;
    const modeDesc =
      data.mode === "job"
        ? `Đã cập nhật vào lô ${data.job_id} & gói .ZIP`
        : "Xuất độc lập từ file tải lên";
    lctResultMeta.textContent = `Xe: ${data.truck_info} · ${fmtBytes(data.size_bytes)} · ${modeDesc}`;

    linkLctDownload.href = data.download_url;
    linkLctDownload.setAttribute("download", data.filename);

    if (data.mode === "job" && data.zip_url) {
      const matchedJob = state.recentJobs.find((j) => j.job_id === data.job_id);
      linkLctZip.href = data.zip_url;
      if (matchedJob?.zip_filename) {
        linkLctZip.setAttribute("download", matchedJob.zip_filename);
      } else {
        linkLctZip.removeAttribute("download");
      }
      linkLctZip.hidden = false;
      state.lctLastJobId = data.job_id;
      btnLctOpenFolder.hidden = false;
    } else {
      linkLctZip.hidden = true;
      state.lctLastJobId = null;
      btnLctOpenFolder.hidden = true;
    }

    listCtResultBox.hidden = false;
    triggerBrowserDownload(data.download_url, data.filename);
    await loadRecentJobs();
    listCtResultBox.scrollIntoView({ behavior: "smooth", block: "nearest" });
  } catch (err) {
    showLctError(
      err?.errorCode === "FILE_CHANGED_ON_DISK"
        ? err.message
        : `Lỗi kết nối khi xuất List chứng từ & BBGN: ${err.message}`,
      err?.errorCode || "NETWORK"
    );
  } finally {
    setLctBusy(false);
  }
});

// Recent Jobs History
async function loadRecentJobs() {
  try {
    const res = await fetch("/api/jobs");
    const data = await res.json();
    const jobs = data.jobs || [];
    state.recentJobs = jobs;
    renderListCtJobOptions();
    document.getElementById("count-history").textContent = String(jobs.length);
    const listEl = document.getElementById("history-list");
    if (!jobs.length) {
      listEl.innerHTML = `<p class="empty-cell">Chưa có bộ chứng từ nào được tạo trong ứng dụng.</p>`;
      return;
    }
    listEl.innerHTML = jobs
      .map((j) => {
        const truckPill = j.list_chung_tu_truck_info
          ? `<span class="pill pill-info hist-truck-pill">Xe: ${esc(j.list_chung_tu_truck_info)}</span>`
          : "";
        return `<div class="history-row">
          <div>
            <div class="hist-title-line">
              <strong>${esc(j.summary.invoice_base_no)}</strong> · Ngày giao ${esc(j.summary.delivery_date)}
              ${truckPill}
            </div>
            <div class="muted-line">${fmtInt(j.summary.total_pcs)} pcs · ${j.summary.total_pallets} Pallet · ${Number(j.summary.total_usd).toLocaleString("en-US", { minimumFractionDigits: 2 })} USD · Mã phiên ${esc(j.job_id)}</div>
          </div>
          <div style="display:flex;gap:0.5rem;flex-wrap:wrap">
            <button type="button" class="btn btn-secondary btn-hist-list-ct" data-job="${esc(j.job_id)}">Điền số xe · Xuất List CT</button>
            <button type="button" class="btn btn-secondary btn-open-hist-folder" data-job="${esc(j.job_id)}">Mở thư mục</button>
            <a class="btn btn-secondary" href="${esc(j.pdf_preview_url)}" target="_blank" rel="noopener">Mở PDF</a>
            <a class="btn btn-primary" href="${esc(j.zip_url)}" download="${esc(j.zip_filename)}">Tải gói .ZIP</a>
          </div>
        </div>`;
      })
      .join("");
    listEl.querySelectorAll(".btn-hist-list-ct").forEach((b) => {
      b.addEventListener("click", () => {
        setTaskMode("list-ct", { jobId: b.dataset.job, focusTruck: true, scroll: true });
      });
    });
    listEl.querySelectorAll(".btn-open-hist-folder").forEach((b) => {
      b.addEventListener("click", () => {
        fetch(`/api/jobs/${encodeURIComponent(b.dataset.job)}/open-folder`, { method: "POST" }).catch(() => {});
      });
    });
  } catch {
    if (!state.recentJobs.length) {
      selectListCtJob.innerHTML = `<option value="">Không tải được danh sách lô — hãy chuyển sang Tải file từ máy</option>`;
      selectListCtJob.disabled = true;
    }
  }
}

// Master Catalog Dialog
async function loadCatalog() {
  try {
    const res = await fetch("/api/catalog");
    const data = await res.json();
    state.catalogItems = data.items || [];
    document.getElementById("catalog-badge").textContent = `${state.catalogItems.length} mã hàng`;
    const dl = document.getElementById("catalog-parts-datalist");
    if (dl) {
      dl.innerHTML = state.catalogItems.map((it) => `<option value="${esc(it.part_no)}"></option>`).join("");
    }
    renderCatalogRows();
  } catch {
    document.getElementById("catalog-badge").textContent = "Danh mục chuẩn";
  }
}

function renderCatalogRows() {
  const q = (document.getElementById("cat-search-input").value || "").trim().toLowerCase();
  const filtered = q
    ? state.catalogItems.filter(
        (it) =>
          it.part_no.toLowerCase().includes(q) ||
          it.part_name.toLowerCase().includes(q) ||
          it.spec.toLowerCase().includes(q)
      )
    : state.catalogItems;

  const tbody = document.getElementById("tbody-catalog");
  tbody.innerHTML = filtered
    .map(
      (it) => `<tr>
        <td><strong>${esc(it.part_no)}</strong></td>
        <td>${esc(it.part_name)}</td>
        <td>${esc(it.spec)}</td>
        <td class="num">${esc(it.unit_weight_g)}</td>
        <td class="num">${esc(it.unit_price_usd)}</td>
        <td class="num">${fmtInt(it.std_pcs_per_ctn)}</td>
        <td><button type="button" class="btn-text btn-edit-cat" data-part="${esc(it.part_no)}">Chọn sửa</button></td>
      </tr>`
    )
    .join("");

  tbody.querySelectorAll(".btn-edit-cat").forEach((btn) => {
    btn.addEventListener("click", () => {
      const found = state.catalogItems.find((x) => x.part_no === btn.dataset.part);
      if (!found) return;
      document.getElementById("cat-part-no").value = found.part_no;
      document.getElementById("cat-part-name").value = found.part_name;
      document.getElementById("cat-spec").value = found.spec;
      document.getElementById("cat-weight").value = found.unit_weight_g;
      document.getElementById("cat-price").value = found.unit_price_usd;
      document.getElementById("cat-ctn").value = found.std_pcs_per_ctn;
      document.getElementById("cat-part-no").focus();
    });
  });
}

function openCatalogDialog(prefillPartNo = "") {
  document.getElementById("cat-save-msg").textContent = "";
  if (prefillPartNo) {
    document.getElementById("cat-part-no").value = prefillPartNo;
  }
  catalogDialog.showModal();
  if (prefillPartNo) {
    document.getElementById("cat-part-name").focus();
  }
}

document.getElementById("btn-open-catalog").addEventListener("click", () => openCatalogDialog(""));
document.getElementById("cat-search-input").addEventListener("input", renderCatalogRows);

document.getElementById("form-catalog-item").addEventListener("submit", async (e) => {
  e.preventDefault();
  const msgEl = document.getElementById("cat-save-msg");
  const submitBtn = e.currentTarget.querySelector('button[type="submit"]');
  if (submitBtn) submitBtn.disabled = true;
  try {
    const payload = {
      part_no: document.getElementById("cat-part-no").value,
      part_name: document.getElementById("cat-part-name").value,
      spec: document.getElementById("cat-spec").value,
      unit_weight_g: document.getElementById("cat-weight").value,
      unit_price_usd: document.getElementById("cat-price").value,
      std_pcs_per_ctn: Number(document.getElementById("cat-ctn").value),
    };
    const res = await fetch("/api/catalog/item", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    });
    const data = await res.json();
    if (!res.ok) {
      msgEl.style.color = "var(--danger)";
      msgEl.textContent = data.detail || "Không thể lưu mã hàng.";
      return;
    }
    msgEl.style.color = "var(--success)";
    msgEl.textContent = `Đã ${data.action === "added" ? "thêm mới" : "cập nhật"} mã ${data.part_no}!`;
    await loadCatalog();
  } catch (err) {
    msgEl.style.color = "var(--danger)";
    msgEl.textContent = `Lỗi kết nối: ${err.message}`;
  } finally {
    if (submitBtn) submitBtn.disabled = false;
  }
});

document.getElementById("btn-import-catalog").addEventListener("click", async (e) => {
  const f = document.getElementById("cat-import-file").files?.[0];
  const msgEl = document.getElementById("cat-save-msg");
  if (!f) {
    msgEl.style.color = "var(--danger)";
    msgEl.textContent = "Vui lòng chọn file Tổng hợp (.xlsx) trước.";
    return;
  }
  const btn = e.currentTarget;
  btn.disabled = true;
  try {
    const fd = new FormData();
    fd.append("file", await materializeUploadFile(f, "File Tổng hợp danh mục"));
    const res = await fetch("/api/catalog/import", { method: "POST", body: fd });
    const data = await res.json();
    if (!res.ok) {
      msgEl.style.color = "var(--danger)";
      msgEl.textContent = data.detail || "Lỗi đồng bộ file Tổng hợp.";
      return;
    }
    msgEl.style.color = "var(--success)";
    msgEl.textContent = `Đồng bộ thành công: thêm mới ${data.added} mã, cập nhật ${data.updated} mã (Tổng ${data.total} mã).`;
    await loadCatalog();
  } catch (err) {
    msgEl.style.color = "var(--danger)";
    msgEl.textContent = `Lỗi kết nối: ${err.message}`;
  } finally {
    btn.disabled = false;
  }
});

let updaterBusy = false;

function setUpdaterStatus(kind, htmlMsg) {
  if (!updaterStatusBox) return;
  updaterStatusBox.classList.remove("is-up-to-date", "is-update-ready", "is-error");
  if (kind === "up-to-date") updaterStatusBox.classList.add("is-up-to-date");
  else if (kind === "ready") updaterStatusBox.classList.add("is-update-ready");
  else if (kind === "error") updaterStatusBox.classList.add("is-error");
  updaterStatusBox.innerHTML = htmlMsg;
}

function setUpdateButtonLabel(text) {
  if (btnCheckUpdateLabel) btnCheckUpdateLabel.textContent = text;
  else if (btnCheckUpdate) btnCheckUpdate.textContent = text;
}

async function checkForAppUpdates(openModal = true) {
  if (!updaterDialog || updaterBusy) return;
  if (openModal && !updaterDialog.open) {
    updaterDialog.showModal();
  }
  if (btnCheckUpdate) {
    btnCheckUpdate.disabled = true;
    setUpdateButtonLabel("Đang kiểm tra...");
  }
  updaterLatestVer.textContent = "Đang kiểm tra...";
  btnConfirmUpdate.hidden = true;
  updaterGuarantees.hidden = true;
  updaterProgress.hidden = false;
  setUpdaterStatus("info", "Đang kết nối tới GitHub Releases để kiểm tra phiên bản mới nhất...");

  try {
    const res = await fetch("/api/updater/check");
    const data = await res.json();
    if (data.current_version) {
      updaterCurVer.textContent = `v${data.current_version}`;
      if (versionBadge) versionBadge.textContent = `v${data.current_version}`;
    }

    if (!res.ok || !data.ok) {
      updaterLatestVer.textContent = "Không truy cập được";
      setUpdaterStatus("error", esc(data.message || "Không thể kiểm tra bản cập nhật trên GitHub."));
      return;
    }

    const latest = data.latest || {};
    const sizeText = latest.asset_size ? ` (${fmtBytes(latest.asset_size)})` : "";
    updaterLatestVer.textContent = `${latest.tag_name || "?"}${sizeText}`;

    if (!data.update_available) {
      setUpdaterStatus(
        "up-to-date",
        `Bạn đang sử dụng phiên bản mới nhất (<strong>v${esc(data.current_version)}</strong>)! Phiên bản trên GitHub hiện tại là <strong>${esc(latest.tag_name)}</strong>.`
      );
      btnConfirmUpdate.hidden = true;
      updaterGuarantees.hidden = true;
      return;
    }

    setUpdaterStatus(
      "ready",
      `Phát hiện bản cập nhật mới <strong>${esc(latest.tag_name)}</strong> trên GitHub! Bấm <strong>Tải về &amp; Khởi động lại ngay</strong> bên dưới để tự động nâng cấp.`
    );
    updaterGuarantees.hidden = false;
    btnConfirmUpdate.hidden = false;
    btnConfirmUpdate.disabled = false;
    btnConfirmUpdate.textContent = `Tải ${latest.tag_name} & Khởi động lại ngay`;
    btnConfirmUpdate.focus();
  } catch (err) {
    updaterLatestVer.textContent = "Lỗi mạng";
    setUpdaterStatus("error", `Lỗi kết nối khi kiểm tra cập nhật: ${esc(err.message)}`);
  } finally {
    updaterProgress.hidden = true;
    if (btnCheckUpdate && !updaterBusy) {
      btnCheckUpdate.disabled = false;
      setUpdateButtonLabel("Cập nhật bản mới");
    }
  }
}

if (updaterDialog) {
  updaterDialog.addEventListener("cancel", (e) => {
    if (updaterBusy) e.preventDefault();
  });
}

if (btnCheckUpdate) {
  btnCheckUpdate.addEventListener("click", () => checkForAppUpdates(true));
}

if (btnConfirmUpdate) {
  btnConfirmUpdate.addEventListener("click", async () => {
    if (updaterBusy) return;
    updaterBusy = true;
    btnConfirmUpdate.disabled = true;
    if (btnUpdaterCancel) btnUpdaterCancel.disabled = true;
    if (btnCheckUpdate) {
      btnCheckUpdate.disabled = true;
      setUpdateButtonLabel("Đang nâng cấp...");
    }
    updaterProgress.hidden = false;
    setUpdaterStatus(
      "info",
      "Đang tải bản <code>CustomsHub-TPV.exe</code> mới nhất từ GitHub Releases và xác thực <code>SHA-256</code> (vui lòng chờ 5–15 giây)..."
    );

    try {
      const res = await fetch("/api/updater/apply", { method: "POST" });
      const data = await res.json();
      if (!res.ok || !data.ok) {
        setUpdaterStatus("error", esc(data.message || "Không thể áp dụng bản cập nhật."));
        btnConfirmUpdate.disabled = false;
        return;
      }
      updaterProgress.hidden = true;
      btnConfirmUpdate.hidden = true;
      setUpdaterStatus(
        "up-to-date",
        `<strong>${esc(data.message)}</strong><br>Cửa sổ hiện tại sẽ tự đóng và mở lại phiên bản <strong>${esc(data.updated_to)}</strong> ngay lập tức.`
      );
    } catch (err) {
      setUpdaterStatus("error", `Lỗi khi tải hoặc ghi bản cập nhật: ${esc(err.message)}`);
      btnConfirmUpdate.disabled = false;
    } finally {
      updaterBusy = false;
      updaterProgress.hidden = true;
      if (btnUpdaterCancel) btnUpdaterCancel.disabled = false;
      if (btnCheckUpdate) {
        btnCheckUpdate.disabled = false;
        setUpdateButtonLabel("Cập nhật bản mới");
      }
    }
  });
}

// Init
(async function init() {
  try {
    const res = await fetch("/api/health");
    const h = await res.json();
    state.nativeFileDialog = Boolean(h.native_file_dialog);
    inputDocDate.value = h.today || localTodayIso();
    if (h.version && versionBadge) {
      versionBadge.textContent = `v${h.version}`;
    }
  } catch {
    inputDocDate.value = localTodayIso();
  }
  await Promise.all([loadCatalog(), loadPoLedger(), loadRecentJobs()]);
})();
