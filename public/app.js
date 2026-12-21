const body = document.body;
const workspaceFrame = document.querySelector(".workspace-frame");
const workspaceSidebar = document.querySelector("#workspace-sidebar");
const sidebarToggle = document.querySelector("#sidebar-toggle");
const sidebarProfile = document.querySelector("#sidebar-profile");
const sidebarProfileAvatar = document.querySelector("#sidebar-profile-avatar");
const sidebarProfileName = document.querySelector("#sidebar-profile-name");
const sidebarProfileGroup = document.querySelector("#sidebar-profile-group");
const loginScreen = document.querySelector("#login-screen");
const loginForm = document.querySelector("#login-form");
const loginPassword = document.querySelector("#login-password");
const loginPasswordToggle = document.querySelector("#login-password-toggle");
const loginMessage = document.querySelector("#login-message");
const passwordChangeForm = document.querySelector("#password-change-form");
const passwordChangeMessage = document.querySelector("#password-change-message");
const receiptForm = document.querySelector("#receipt-form");
const receiptUnit = document.querySelector("#receipt-unit");
const dateInput = document.querySelector("#receipt-date");
const formMessage = document.querySelector("#form-message");
const receiptList = document.querySelector("#receipt-list");
const countOutput = document.querySelector("#receipt-count");
const totalOutput = document.querySelector("#receipt-total");
const exportPanel = document.querySelector("#export-panel");
const exportMessage = document.querySelector("#export-message");
const adminPanel = document.querySelector("#admin-panel");
const receiptImageInput = document.querySelector("#receipt-image");
const oneDriveStatus = document.querySelector("#onedrive-status");
const oneDriveConnectButton = document.querySelector("#onedrive-connect-button");
const visitationForm = document.querySelector("#visitation-form");
const visitationUnit = document.querySelector("#visitation-unit");
const visitationImageInput = document.querySelector("#visitation-images");
const visitationFilterForm = document.querySelector("#visitation-filter-form");
const visitationAreaFilter = document.querySelector("#visitation-filter-area");
const visitationBranchFilter = document.querySelector("#visitation-filter-branch");
const visitationFilterMessage = document.querySelector("#visitation-filter-message");
const visitationList = document.querySelector("#visitation-list");
const visitationCountOutput = document.querySelector("#visitation-count");
const visitationImageCountOutput = document.querySelector("#visitation-image-count");
const visitationFormMessage = document.querySelector("#visitation-form-message");
const visitationUploadSummary = document.querySelector("#visitation-upload-summary");

const pesoFormatter = new Intl.NumberFormat("en-PH", { style: "currency", currency: "PHP" });
const dateFormatter = new Intl.DateTimeFormat("en-PH", {
  year: "numeric", month: "short", day: "numeric", timeZone: "UTC"
});
const dateTimeFormatter = new Intl.DateTimeFormat("en-PH", {
  year: "numeric", month: "short", day: "numeric",
  hour: "numeric", minute: "2-digit", timeZone: "Asia/Manila"
});
const appState = {
  user: null,
  fields: [],
  particulars: [],
  groups: [],
  users: [],
  permissions: [],
  editingReceiptId: null,
  editingUserId: null,
  editingGroupId: null,
  editingFieldId: null,
  receipts: [],
  adminModule: null,
  editingReceiptHasImage: false,
  module: "receipts",
  workspaceView: "module",
  visitations: [],
  visitationFilters: { areas: [], branches: [] },
  organization: { units: [], users: [] }
};

const mobileNavigationMedia = window.matchMedia("(max-width: 760px)");

function setSidebarExpanded(expanded) {
  if (!expanded && workspaceSidebar.contains(document.activeElement)) {
    sidebarToggle.focus();
  }
  workspaceFrame.classList.toggle("sidebar-collapsed", !expanded);
  sidebarToggle.setAttribute("aria-expanded", String(expanded));
  sidebarToggle.setAttribute("aria-label", expanded ? "Collapse workspace navigation" : "Expand workspace navigation");
  sidebarToggle.title = expanded ? "Collapse workspace navigation" : "Expand workspace navigation";
}

setSidebarExpanded(!mobileNavigationMedia.matches);
sidebarToggle.addEventListener("click", () => {
  setSidebarExpanded(sidebarToggle.getAttribute("aria-expanded") !== "true");
});
document.addEventListener("keydown", (event) => {
  if (event.key === "Escape" && sidebarToggle.getAttribute("aria-expanded") === "true") {
    setSidebarExpanded(false);
  }
});
mobileNavigationMedia.addEventListener("change", (event) => {
  if (event.matches) setSidebarExpanded(false);
});

function localDateString(date = new Date()) {
  const localDate = new Date(date.getTime() - date.getTimezoneOffset() * 60_000);
  return localDate.toISOString().slice(0, 10);
}

function showMessage(element, text, isError = false) {
  element.textContent = text;
  element.classList.toggle("error", isError);
}

let lifetime = new AbortController();
let transfers = createTransfers(api, lifetime.signal);
const attempts = new Map();
const requests = new Map();

function submission(path, method, data) {
  const body = JSON.stringify(data);
  let attempt = attempts.get(path);
  if (attempt?.body !== body) {
    const key = Array.from(crypto.getRandomValues(new Uint8Array(16)), b => b.toString(16).padStart(2,"0")).join("");
    attempt = {body, key};
    attempts.set(path, attempt);
  }
  return api(path, {method, body, headers:{"Content-Type":"application/json","Idempotency-Key":attempt.key}})
    .then(result => { attempts.delete(path); return result; });
}

async function readJson(response) {
  if (response.status === 204) return {};
  const body = await response.json().catch(() => {
    if (response.ok) throw new TypeError("The response was interrupted. Please retry.");
    return {};
  });
  if (!response.ok) throw Object.assign(new Error(body.error || "Something went wrong. Please try again."), {
    status:response.status, retryAfter:response.headers.get("Retry-After")
  });
  return body;
}

async function api(path, options = {}) {
  const dedupe = !options.method && !options.signal;
  if (dedupe && requests.has(path)) return requests.get(path);
  const owner = lifetime.signal;
  const operation = (async () => {
    const retryable = !options.method || !!options.headers?.["Idempotency-Key"] || path.endsWith("/image-upload-status");
    for (let attempt = 0; ; attempt++) {
      const signal = timedSignal(options.signal ? [owner,options.signal] : [owner],options.method ? 90000 : 25000);
      try {
        const response = await fetch(path, {...options, cache:"no-store", signal});
        if (response.status === 401 && appState.user) {
          setAuthenticated(null);
          showMessage(loginMessage, "Your session has ended. Sign in again.");
        }
        const result = await readJson(response);
        requireActive(owner);
        return result;
      } catch (error) {
        const loginNetworkError = path === "/api/auth/login" && error instanceof TypeError;
        if ((!retryable && !loginNetworkError) || attempt >= 2 || owner.aborted || options.signal?.aborted ||
            !(error instanceof TypeError || error.name === "TimeoutError" || [429,502,503,504].includes(error.status))) throw error;
        const header = error.retryAfter;
        const delay = header && (/^\d+$/.test(header) ? Number(header)*1000 : Date.parse(header)-Date.now());
        if (delay > 30000) throw error;
        await new Promise(resolve => setTimeout(resolve, Math.max(delay || 0, (250+Math.random()*250)*2**attempt)));
      }
    }
  })();
  if (dedupe) requests.set(path,operation);
  try { return await operation; }
  finally { if (requests.get(path) === operation) requests.delete(path); }
}

function userHas(permission) {
  return Boolean(appState.user?.permissions.includes(permission));
}

function setAuthenticated(user) {
  const signedOut = appState.user && !user;
  appState.user = user;
  if (!user) {
    lifetime.abort();
    lifetime = new AbortController();
    transfers = createTransfers(api, lifetime.signal);
    requests.clear();
    attempts.clear();
    clearTimeout(searchTimer);
    for (const kind of Object.keys(pages)) {
      pages[kind].controller?.abort();
      pages[kind] = {};
      document.querySelector("#"+kind+"-more").hidden = true;
    }
    for (const form of document.forms) form.reset();
    for (const select of [receiptUnit, visitationUnit]) select.replaceChildren();
    for (const key of Object.keys(appState)) {
      if (Array.isArray(appState[key])) appState[key] = [];
      if (key.startsWith("editing")) appState[key] = null;
    }
    appState.organization = {units:[],users:[]};
    appState.visitationFilters = {areas:[],branches:[]};
    visitationList.replaceChildren();
    visitationCountOutput.textContent = visitationImageCountOutput.textContent = "—";
    for (const el of document.querySelectorAll("tbody, .form-message, #sidebar-profile-name, #sidebar-profile-group, #sidebar-profile-avatar, #onedrive-status")) el.replaceChildren();
    appState.adminModule = null;
    appState.workspaceView = "module";
    if (signedOut) window.location.replace("/index.html");
  }
  body.classList.toggle("authenticated", Boolean(user));
  sidebarProfile.hidden = !user;
  if (user) {
    const displayName = user.displayName || "User";
    sidebarProfileName.textContent = displayName;
    sidebarProfileGroup.textContent = user.groupName || "";
    sidebarProfileAvatar.textContent = displayName
      .split(/\s+/)
      .filter(Boolean)
      .slice(0, 2)
      .map((part) => part[0].toUpperCase())
      .join("");
  }
  document.querySelector(".dashboard").hidden = !user;
  const hasAdministration = user && [
    "users:manage", "groups:manage", "fields:manage", "particulars:manage", "visitations:settings_manage"
  ].some(userHas);
  const sidebarAdminLink = document.querySelector("#sidebar-admin-link");
  if (sidebarAdminLink) sidebarAdminLink.hidden = !hasAdministration;
  document.querySelector(".entry-card").hidden = !userHas("receipts:create");
  document.querySelector(".visitation-card").hidden = !userHas("visitations:create");
  exportPanel.hidden = !userHas("receipts:export");
  showAdminPanes();
  const hasVisitationAccess = user && [
    "visitations:create", "visitations:read_own", "visitations:read_all"
  ].some(userHas);
  document.querySelector(".module-tab[data-module='visitation']").hidden = !hasVisitationAccess;
  visitationFilterForm.hidden = !userHas("visitations:filter");
  if (!hasVisitationAccess && appState.module === "visitation") appState.module = "receipts";
  showWorkspaceView();

  if (!user) {
    receiptList.replaceChildren();
    countOutput.textContent = "—";
    totalOutput.textContent = "—";
  }
}

function showWorkspaceView() {
  const hasAdministration = userHas("users:manage") ||
    userHas("groups:manage") ||
    userHas("fields:manage") ||
    userHas("particulars:manage") ||
    userHas("visitations:settings_manage");
  const isAdminView = Boolean(appState.user && hasAdministration && appState.workspaceView === "admin");
  document.querySelector("#workspace-welcome").hidden = isAdminView;
  document.querySelector("#receipt-module").hidden = isAdminView || appState.module !== "receipts";
  document.querySelector("#visitation-module").hidden = isAdminView || appState.module !== "visitation";
  adminPanel.hidden = !isAdminView;
  document.querySelector("#sidebar-admin-link").classList.toggle("is-active", isAdminView);
  for (const tab of document.querySelectorAll(".module-tab")) {
    tab.classList.toggle("is-active", !isAdminView && tab.dataset.module === appState.module);
  }
}

function showModule() {
  appState.workspaceView = "module";
  showWorkspaceView();
}

async function loadOneDriveStatus() {
  if (!userHas("users:manage")) return;
  try {
    const status = await api("/api/onedrive/status");
    if (!status.configured) {
      oneDriveStatus.textContent = "Setup required: configure MICROSOFT_CLIENT_ID and MICROSOFT_CLIENT_SECRET on the server.";
      oneDriveConnectButton.disabled = true;
      return;
    }
    oneDriveConnectButton.disabled = false;
    oneDriveStatus.textContent = status.connected
      ? `Connected to ${status.accountEmail || "your corporate OneDrive account"}.`
      : "Not connected. Connect the ZFC corporate account before uploading receipt attachments.";
    oneDriveConnectButton.textContent = status.connected ? "Switch OneDrive account" : "Connect OneDrive";
  } catch (error) {
    oneDriveStatus.textContent = `Could not check connection: ${error.message}`;
    oneDriveConnectButton.disabled = true;
  }
}
oneDriveConnectButton.addEventListener("click", () => { window.location.href = "/api/onedrive/connect"; });

document.querySelectorAll(".module-tab").forEach((tab) => {
  tab.addEventListener("click", async () => {
    appState.module = tab.dataset.module;
    showModule();
    setSidebarExpanded(false);
    loadEntryUnits();
    if (appState.module === "visitation") await loadVisitationData();
  });
});

document.querySelector("#sidebar-admin-link").addEventListener("click", () => {
  if (document.querySelector("#sidebar-admin-link").hidden) return;
  appState.adminModule = null;
  appState.workspaceView = "admin";
  showAdminPanes();
  showWorkspaceView();
  setSidebarExpanded(false);
});

function makeElement(tag, className, text) {
  const element = document.createElement(tag);
  if (className) element.className = className;
  if (text !== undefined) element.textContent = text;
  return element;
}

function formatVisitationDate(value) {
  const date = value instanceof Date ? value : new Date(value);
  return Number.isNaN(date.getTime()) ? "Date unavailable" : dateFormatter.format(date);
}

function formatVisitationDateTime(value) {
  if (!value) return "Date unavailable";
  const normalizedValue = typeof value === "string" && /^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}$/.test(value)
    ? `${value.replace(" ", "T")}Z`
    : value;
  const date = normalizedValue instanceof Date ? normalizedValue : new Date(normalizedValue);
  return Number.isNaN(date.getTime()) ? "Date unavailable" : dateTimeFormatter.format(date);
}

function createCustomControl(field, value = "") {
  let control;
  if (field.type === "select") {
    control = makeElement("select");
    const blankOption = makeElement("option", "", field.required ? "Choose an option…" : "—");
    blankOption.value = "";
    control.append(blankOption);
    for (const optionValue of field.options) {
      const option = makeElement("option", "", optionValue);
      option.value = optionValue;
      control.append(option);
    }
  } else {
    control = makeElement("input");
    control.type = field.type === "number" ? "number" : field.type === "date" ? "date" : "text";
    if (field.type === "number") control.step = "any";
    if (field.type === "text") control.maxLength = 1000;
  }
  control.id = `receipt-custom-${field.id}`;
  control.dataset.customFieldId = String(field.id);
  control.required = field.required;
  control.value = value;
  return control;
}

function renderReceiptFields(values = {}) {
  const container = document.querySelector("#custom-inputs");
  container.replaceChildren();
  for (const field of appState.fields) {
    const wrapper = makeElement("div", "dynamic-field");
    const label = makeElement("label", "", field.label);
    label.htmlFor = `receipt-custom-${field.id}`;
    if (field.required) {
      const required = makeElement("span", "required", " *");
      label.append(required);
    }
    wrapper.append(label, createCustomControl(field, values[String(field.id)] || ""));
    container.append(wrapper);
  }
}

function updateEntryControls(select) {
  const editing = select === receiptUnit && Boolean(appState.editingReceiptId);
  const busy = select.form.getAttribute("aria-busy") === "true";
  select.parentElement.hidden = editing;
  select.disabled = editing || busy || select.options.length < 2;
  select.form.querySelector("button[type=submit]").disabled = busy || (!editing && !select.value);
}

async function loadEntryUnits() {
  if (!userHas("receipts:create") && !userHas("visitations:create")) return;
  let units;
  try {
    ({ units } = await api("/api/organization/assignments"));
  } catch (error) {
    if (!appState.user || error.name === "AbortError") return;
    for (const select of [receiptUnit, visitationUnit]) {
      if (!select.value) select.replaceChildren(new Option("Refresh to load assignments", ""));
      showMessage(select.form.querySelector(".form-message"), "Could not load assignments. Use Refresh to try again.", true);
    }
    return;
  }
  for (const select of [receiptUnit, visitationUnit]) {
    if (select.form.getAttribute("aria-busy") === "true") continue;
    const previous = select.value;
    const keepChoice = previous && !select.selectedOptions[0].defaultSelected;
    select.replaceChildren();
    for (const unit of units) {
      const name = unit.type === "branch" ? `${unit.areaName} / ${unit.name}` : unit.name;
      const label = unit.isPrimary && units.length > 1 ? `${name} (primary)` : name;
      select.add(new Option(label, String(unit.id), unit.isPrimary, unit.isPrimary));
    }
    if (!units.length) {
      select.add(new Option("No assignment · Contact admin", ""));
    } else if (keepChoice && units.some(unit => String(unit.id) === previous)) {
      select.value = previous;
    }
    if (previous && select.value !== previous) {
      showMessage(select.form.querySelector(".form-message"), "Your assignments changed. Check the selected unit before saving.", true);
    }
    updateEntryControls(select);
  }
}

function collectReceiptPayload() {
  const data = new FormData(receiptForm);
  const customValues = {};
  for (const control of receiptForm.querySelectorAll("[data-custom-field-id]")) {
    customValues[control.dataset.customFieldId] = control.value;
  }
  return {
    date: data.get("date"),
    siOrNumber: data.get("siOrNumber"),
    particularsCategory: data.get("particularsCategory"),
    particularsDetail: data.get("particularsDetail"),
    amount: Number(data.get("amount")),
    customValues
  };
}

function renderReceipts(receipts) {
  appState.receipts = receipts;
  countOutput.textContent = pages.receipts.totalCount.toLocaleString("en-PH");
  totalOutput.textContent = pesoFormatter.format(pages.receipts.totalAmount);
  if (!receipts.length) {
    const empty = makeElement("div", "empty-state");
    empty.append(
      makeElement("strong", "", "No matching receipts."),
      makeElement("span", "", "Try changing the filters or record the first receipt.")
    );
    receiptList.replaceChildren(empty);
    return;
  }

  const nodes = [];
  const existing = new Map([...receiptList.children].map(node => [node.record?.id,node]));
  for (const receipt of receipts) {
    const old = existing.get(receipt.id);
    if (old?.record && JSON.stringify(old.record) === JSON.stringify(receipt)) { nodes.push(old); continue; }
    const item = makeElement("article", "receipt-item");
    const main = makeElement("div", "receipt-main");
    const number = makeElement("div", "receipt-number");
    number.append(
      makeElement("span", "", receipt.siOrNumber),
      makeElement("span", "receipt-date", dateFormatter.format(new Date(`${receipt.date}T00:00:00Z`)))
    );
    const particulars = makeElement("div", "receipt-particulars", receipt.particulars);
    const unitLabel = receipt.organizationUnitName ? ` · ${receipt.organizationUnitName}` : "";
    const meta = makeElement("div", "receipt-particulars receipt-owner", `Entered by ${receipt.creatorName || "former user"}${unitLabel}`);
    main.append(number, particulars, meta);
    const detail = makeElement("div", "receipt-side");
    detail.append(makeElement("div", "receipt-amount", pesoFormatter.format(receipt.amount)));
    const actions = makeElement("div", "receipt-actions");
    if (receipt.canEdit) {
      const editButton = makeElement("button", "table-action", "Edit");
      editButton.type = "button";
      editButton.addEventListener("click", () => editReceipt(receipt));
      actions.append(editButton);
    }
    if (receipt.canDelete) {
      const deleteButton = makeElement("button", "table-action danger", "Delete");
      deleteButton.type = "button";
      deleteButton.addEventListener("click", () => deleteReceipt(receipt));
      actions.append(deleteButton);
    }
    detail.append(actions);
    item.append(main, detail);
    if (receipt.hasAttachment || receipt.hasImage) {
      const attachmentType = receipt.attachmentType || (receipt.hasImage ? "image/jpeg" : "");
      const attachmentName = receipt.attachmentName || "Receipt attachment";
      const attachmentPath = `/api/receipts/${receipt.id}/image`;
      if (attachmentType.startsWith("image/")) {
        const imageLink = makeElement("a", "receipt-image-link");
        imageLink.href = attachmentPath;
        thumbnail(imageLink,attachmentPath,"Receipt attachment " + attachmentName);
        item.append(imageLink);
      } else {
        const attachmentLink = makeElement("a", "receipt-file-link", `Open attachment: ${attachmentName}`);
        attachmentLink.href = attachmentPath;
        item.append(attachmentLink);
      }
    }
    if (Object.keys(receipt.customValues || {}).length) {
      const custom = makeElement("div", "receipt-custom-preview");
      for (const field of appState.fields) {
        const value = receipt.customValues[String(field.id)];
        if (value) custom.append(makeElement("span", "", `${field.label}: ${value}`));
      }
      if (custom.childElementCount) item.append(custom);
    }
    item.record = receipt;
    nodes.push(item);
  }
  reconcile(receiptList,nodes);
}

function buildFilterQuery() {
  const params = new URLSearchParams();
  const values = [
    ["siOrNumber", "#filter-number"], ["from", "#filter-from"], ["to", "#filter-to"],
    ["amountMin", "#filter-amount-min"], ["amountMax", "#filter-amount-max"],
    ["groupId", "#filter-group"], ["userId", "#filter-user"],
    ["particularCategory", "#filter-particular-category"]
  ];
  for (const [key, selector] of values) {
    const value = document.querySelector(selector).value.trim();
    if (value) params.set(key, value);
  }
  for (const control of document.querySelectorAll("[data-filter-field-id]")) {
    if (control.value) params.set(`cf_${control.dataset.filterFieldId}`, control.value);
  }
  return params;
}

function renderParticularsSelect(selectedValue = "") {
  const select = document.querySelector("#particulars");
  fillSelect(
    select,
    appState.particulars.map((item) => ({ label: item.label, value: item.label })),
    "Choose a category…"
  );
  if (selectedValue && !appState.particulars.some((item) => item.label === selectedValue)) {
    const legacyOption = makeElement("option", "", `${selectedValue} (hidden)`);
    legacyOption.value = selectedValue;
    select.append(legacyOption);
  }
  select.value = selectedValue;
  updateParticularsDetailVisibility();
}

function updateParticularsDetailVisibility() {
  const isOthers = document.querySelector("#particulars").value.toLowerCase() === "others";
  const detailWrap = document.querySelector("#particulars-detail-wrap");
  detailWrap.hidden = !isOthers;
  document.querySelector("#particulars-detail").required = isOthers;
}

document.querySelector("#particulars").addEventListener("change", updateParticularsDetailVisibility);

const pages = {receipts:{}, visitations:{}};

function reconcile(container, nodes) {
  const keep = new Set(nodes);
  for (const node of Array.from(container.children)) if (!keep.has(node)) node.remove();
  nodes.forEach((node,index) => {
    if (container.children[index] !== node) container.insertBefore(node,container.children[index] || null);
  });
}

function thumbnail(link, path, label) {
  const image = makeElement("img","receipt-image-thumbnail");
  image.loading = "lazy";
  image.decoding = "async";
  image.referrerPolicy = "no-referrer";
  image.alt = label;
  let retry = false;
  image.addEventListener("error", () => {
    if (!image.isConnected) return;
    if (!retry) {
      retry = true;
      image.src = path + "?thumbnail=1&retry=1";
    } else link.replaceChildren(makeElement("span","visitation-image-fallback","Preview unavailable. Open original"));
  });
  image.src = path + "?thumbnail=1";
  link.append(image);
}

async function loadPage(kind, params, {more=false, recordId} = {}) {
  if (!appState.user) return false;
  if (!(userHas(kind+":read_all") || userHas(kind+":read_own"))) {
    const list = kind === "receipts" ? receiptList : visitationList;
    list.replaceChildren(makeElement("div","empty-state","Your group cannot view this list."));
    return false;
  }
  const page = pages[kind];
  const receipts = kind === "receipts";
  const message = receipts ? formMessage : visitationFilterMessage;
  const button = document.querySelector("#" + kind + "-more");
  if (more && !page.nextCursor) return false;
  const query = params?.toString() ?? page.query ?? "";
  const url = new URLSearchParams(query);
  if (more) url.set("cursor",page.nextCursor);
  if (recordId) url.set("recordId",recordId);
  const path = "/api/" + kind + (url.size ? "?" + url : "");
  if (page.path === path) return page.pending;
  page.controller?.abort();
  const controller = new AbortController();
  Object.assign(page, {controller, path});
  button.disabled = true;
  page.pending = (async () => {
    try {
      const data = await api(path,{signal:controller.signal});
      if (controller.signal.aborted || !appState.user) return false;
      const rows = new Map((more || recordId ? appState[kind] : []).map(row=>[row.id,row]));
      if (recordId) rows.delete(recordId);
      for (const row of data[kind]) rows.set(row.id,row);
      if (!recordId) page.nextCursor = data.nextCursor;
      Object.assign(page,{query,totalCount:data.totalCount,totalAmount:data.totalAmount,totalImages:data.totalImages});
      button.hidden = !page.nextCursor;
      const ordered = [...rows.values()].sort((a,b) => b.date.localeCompare(a.date) || b.id-a.id);
      if (receipts) renderReceipts(ordered);
      else {
        if (!recordId && !more) renderVisitationFilterOptions(data.filters);
        renderVisitations(ordered);
      }
      return true;
    } catch (error) {
      if (controller.signal.aborted) return false;
      if ([401,403].includes(error.status)) {
        appState[kind] = [];
        (receipts ? receiptList : visitationList).replaceChildren();
        button.hidden = true;
      }
      showMessage(message, recordId ? "Saved. Refresh to synchronize this list." : error.message,true);
      return false;
    } finally {
      if (page.controller === controller) {
        page.path = null;
        page.pending = null;
        button.disabled = false;
      }
    }
  })();
  return page.pending;
}

function loadReceipts(useExportFilters = false) {
  return loadPage("receipts", useExportFilters && userHas("receipts:export") ? buildFilterQuery() : new URLSearchParams());
}

for (const kind of Object.keys(pages)) {
  document.querySelector("#" + kind + "-more").addEventListener("click",()=>loadPage(kind,null,{more:true}));
}

let searchTimer;
document.querySelector("#filter-number").addEventListener("input", () => {
  clearTimeout(searchTimer);
  searchTimer = setTimeout(() => loadReceipts(true),350);
});

function synchronize(kind, recordId) {
  const page = pages[kind];
  // Serialize concurrent row changes without cancelling an active filter or cursor request.
  const previous = page.sync;
  page.sync = (async () => {
    await previous;
    if (page.pending) await page.pending;
    if (pages[kind] === page) await loadPage(kind,null,{recordId});
  })();
  return page.sync;
}

function setReceiptEditing(receipt = null) {
  appState.editingReceiptId = receipt?.id ?? null;
  updateEntryControls(receiptUnit);
  appState.editingRevision = receipt?.revision;
  appState.editingReceiptHasImage = Boolean(receipt?.hasAttachment ?? receipt?.hasImage);
  const hasAttachment = Boolean(receipt?.hasAttachment ?? receipt?.hasImage);
  document.querySelector("#save-button").innerHTML = receipt
    ? '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="m5 12 4 4L19 6" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/></svg>Update receipt'
    : '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M5 12.5 9.5 17 19 7.5" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/></svg>Save receipt';
  document.querySelector("#receipt-form-heading").textContent = receipt ? "Edit receipt" : "Record a receipt";
  document.querySelector("#receipt-form-eyebrow").textContent = receipt ? "UPDATE ENTRY" : "NEW ENTRY";
  document.querySelector("#receipt-cancel-edit").hidden = !receipt;
  receiptImageInput.disabled = false;
  receiptImageInput.value = "";
  receiptImageInput.required = !hasAttachment;
  document.querySelector("#receipt-image-label").firstChild.textContent = hasAttachment
    ? "Replace receipt attachment "
    : "Receipt attachment ";
  document.querySelector("#receipt-image-required").hidden = hasAttachment;
  const currentImage = document.querySelector("#receipt-image-current");
  currentImage.hidden = !hasAttachment;
  currentImage.textContent = hasAttachment
    ? "A file is already attached. Choose another file to replace it, or leave this empty to keep the current attachment."
    : "";
}

function editReceipt(receipt) {
  receiptForm.elements.date.value = receipt.date;
  receiptForm.elements.siOrNumber.value = receipt.siOrNumber;
  const category = receipt.particularsCategory || "Others";
  renderParticularsSelect(category);
  document.querySelector("#particulars-detail").value = receipt.particularsDetail ||
    (receipt.particularsCategory ? "" : receipt.particulars);
  receiptForm.elements.amount.value = receipt.amount.toFixed(2);
  renderReceiptFields(receipt.customValues || {});
  setReceiptEditing(receipt);
  showMessage(formMessage, "Editing your receipt. Save your changes or cancel.");
  document.querySelector("#receipt-form").scrollIntoView({ behavior: "smooth", block: "start" });
}

async function deleteReceipt(receipt) {
  if (!window.confirm(`Delete receipt ${receipt.siOrNumber}? Its OneDrive attachment will also be moved to the OneDrive recycle bin. This cannot be undone here.`)) return;
  try {
    const result = await api(`/api/receipts/${receipt.id}`, { method:"DELETE", headers:{"X-Receipt-Revision":String(receipt.revision)} });
    if (result.warning) window.alert(result.warning);
    await synchronize("receipts",receipt.id);
  } catch (error) {
    window.alert(error.message);
  }
}

async function uploadReceiptImageFile(file, receiptId, organizationUnitId, onProgress) {
  const maxBytes = 15 * 1024 * 1024;
  const supportedExtensions = [".jpg", ".jpeg", ".png", ".webp", ".gif", ".pdf", ".doc", ".docx", ".xls", ".xlsx", ".ppt", ".pptx", ".txt", ".csv"];
  const extension = `.${file.name.split(".").at(-1)}`.toLowerCase();
  if (file.size > maxBytes) throw new Error("Receipt attachments must be 15 MB or smaller.");
  if (!supportedExtensions.includes(extension)) {
    throw new Error("Choose an image, PDF, Word, Excel, PowerPoint, TXT, or CSV file.");
  }
  const result = await transfers.send(file, "receipts", receiptId, onProgress, organizationUnitId);
  return { imageUploadToken:result.uploadToken, imageFileId:result.fileId };
}

receiptForm.addEventListener("submit", async (event) => {
  event.preventDefault();
  const button = document.querySelector("#save-button");
  if (button.disabled) return;
  const editingId = appState.editingReceiptId;
  const editingHasImage = appState.editingReceiptHasImage;
  const revision = appState.editingRevision;
  let pendingImageUpload = null;
  receiptForm.setAttribute("aria-busy", "true");
  updateEntryControls(receiptUnit);
  button.textContent = editingId ? "Updating receipt…" : "Saving receipt…";
  showMessage(formMessage, "");
  try {
    const payload = collectReceiptPayload();
    if (!editingId) payload.organizationUnitId = Number(receiptUnit.value);
    if (receiptImageInput.files?.[0]) {
      const file = receiptImageInput.files[0];
      pendingImageUpload = await uploadReceiptImageFile(file, editingId, payload.organizationUnitId, (percent) => {
        button.textContent = `Uploading attachment (${percent}%)…`;
      });
      Object.assign(payload, pendingImageUpload);
    }
    if (editingId) payload.revision = revision;
    const result = await submission(editingId ? "/api/receipts/" + editingId : "/api/receipts", editingId ? "PUT":"POST", payload);
    if (receiptImageInput.files[0]) transfers.forget(receiptImageInput.files[0]);
    receiptForm.reset();
    dateInput.value = localDateString();
    renderParticularsSelect();
    document.querySelector("#particulars-detail").value = "";
    renderReceiptFields();
    setReceiptEditing();
    showMessage(
      formMessage,
      result.warning
        ? `Receipt updated, but ${result.warning}`
        : editingId
          ? (result.attachmentUpdated ?? result.imageUpdated)
            ? "Receipt updated and attachment replaced."
            : editingHasImage ? "Receipt updated. Existing attachment was kept." : "Receipt updated."
          : "Receipt saved to the shared register."
    );
    await synchronize("receipts", editingId || result.id);
  } catch (error) {
    showMessage(formMessage,error.message,true);
    if (error.status === 403 && !editingId) loadEntryUnits();
  } finally {
    receiptForm.removeAttribute("aria-busy");
    updateEntryControls(receiptUnit);
    if (button.textContent.includes("…")) button.textContent = editingId ? "Update receipt" : "Save receipt";
  }
});

document.querySelector("#receipt-cancel-edit").addEventListener("click", () => {
  receiptForm.reset();
  dateInput.value = localDateString();
  renderParticularsSelect();
  document.querySelector("#particulars-detail").value = "";
  renderReceiptFields();
  setReceiptEditing();
  showMessage(formMessage, "");
});

async function loadVisitations() {
  showMessage(visitationFilterMessage, "");
  const params = new URLSearchParams();
  if (userHas("visitations:filter")) {
    for (const [key,value] of new FormData(visitationFilterForm)) if (value) params.set(key,value);
  }
  return loadPage("visitations",params);
}

function renderVisitationFilterOptions(filters) {
  appState.visitationFilters = {
    areas: filters.areas,
    branches: filters.branches
  };
  const selectedAreaId = visitationAreaFilter.value;
  visitationAreaFilter.replaceChildren(makeElement("option", "", "All areas"));
  visitationAreaFilter.options[0].value = "";
  for (const area of filters.areas) {
    const option = makeElement("option", "", area.name);
    option.value = String(area.id);
    visitationAreaFilter.append(option);
  }
  visitationAreaFilter.value = filters.areas.some((area) => String(area.id) === selectedAreaId)
    ? selectedAreaId
    : "";
  updateVisitationBranchOptions();
}

function updateVisitationBranchOptions() {
  const selectedAreaId = visitationAreaFilter.value;
  const selectedBranchId = visitationBranchFilter.value;
  const branches = appState.visitationFilters.branches.filter((branch) =>
    !selectedAreaId || String(branch.parentId) === selectedAreaId
  );
  visitationBranchFilter.replaceChildren(makeElement("option", "", "All branches"));
  visitationBranchFilter.options[0].value = "";
  for (const branch of branches) {
    const option = makeElement("option", "", branch.name);
    option.value = String(branch.id);
    visitationBranchFilter.append(option);
  }
  visitationBranchFilter.disabled = branches.length === 0;
  visitationBranchFilter.value = branches.some((branch) => String(branch.id) === selectedBranchId)
    ? selectedBranchId
    : "";
}

function renderVisitations(visitations) {
  appState.visitations = visitations;
  visitationCountOutput.textContent = pages.visitations.totalCount.toLocaleString("en-PH");
  visitationImageCountOutput.textContent = pages.visitations.totalImages.toLocaleString("en-PH");
  if (!visitations.length) {
    const hasFilters = [...new FormData(visitationFilterForm).values()]
      .some((value) => typeof value === "string" && value.trim());
    visitationList.replaceChildren(makeElement(
      "div",
      "empty-state",
      hasFilters ? "No proof uploads match these filters." : "No proof images have been uploaded yet."
    ));
    return;
  }
  const nodes = [];
  const existing = new Map([...visitationList.children].map(node => [node.record?.id,node]));
  for (const visit of visitations) {
    const old = existing.get(visit.id);
    if (old?.record && JSON.stringify(old.record) === JSON.stringify(visit)) { nodes.push(old); continue; }
    const isProofUpload = visit.clientName === "Proof upload";
    const item = makeElement("article", `receipt-item visitation-item${isProofUpload ? " proof-upload-item" : ""}`);
    const main = makeElement("div", "receipt-main");
    const heading = makeElement("div", "receipt-number");
    if (isProofUpload) {
      heading.append(makeElement("span", "receipt-date", `Date & time: ${formatVisitationDateTime(visit.createdAt)}`));
    } else {
      heading.append(
        makeElement("span", "", visit.clientName),
        makeElement("span", "receipt-date", formatVisitationDate(visit.date))
      );
    }
    main.append(heading);
    main.append(makeElement("div", "receipt-owner", `Uploaded by: ${visit.creatorName || "former user"}`));
    main.append(makeElement("div", "receipt-particulars", `Assigned Area/Branch: ${visit.branch || "General"}`));
    const contactDetails = [
      visit.contactPerson ? `Contact: ${visit.contactPerson}` : null,
      visit.location ? `Location: ${visit.location}` : null
    ].filter(Boolean);
    if (contactDetails.length) main.append(makeElement("div", "receipt-owner", contactDetails.join(" · ")));
    if (visit.notes) main.append(makeElement("div", "visitation-notes", visit.notes));
    const side = makeElement("div", "receipt-side");
    const actions = makeElement("div", "receipt-actions");
    if (visit.canDelete) {
      const deleteButton = makeElement("button", "table-action danger", "Delete");
      deleteButton.type = "button";
      deleteButton.addEventListener("click", () => deleteVisitation(visit));
      actions.append(deleteButton);
    }
    side.append(actions);
    item.append(main, side);
    const imageGrid = makeElement("div", "visitation-image-grid");
    for (const attachment of visit.attachments) {
      const attachmentItem = makeElement("div", "visitation-attachment");
      const attachmentTitle = makeElement("a", "visitation-attachment-title", attachment.name);
      attachmentTitle.href = attachment.path;
      attachmentItem.append(attachmentTitle);
      if (attachment.mimeType?.startsWith("image/")) {
        const link = makeElement("a", "receipt-image-link");
        link.href = attachment.path;
        thumbnail(link,attachment.path,"Client visitation proof " + attachment.name);
        attachmentItem.append(link);
      }
      imageGrid.append(attachmentItem);
    }
    item.append(imageGrid);
    item.record = visit;
    nodes.push(item);
  }
  reconcile(visitationList,nodes);
}

async function deleteVisitation(visit) {
  if (!window.confirm("Delete this proof upload? Its OneDrive images will also be deleted.")) return;
  try {
    const result = await api(`/api/visitations/${visit.id}`, { method:"DELETE" });
    if (result.warning) window.alert(result.warning);
    await synchronize("visitations",visit.id);
  } catch (error) {
    window.alert(error.message);
  }
}

async function uploadVisitationImageFile(file, organizationUnitId, onProgress) {
  const supportedExtensions = [".jpg", ".jpeg", ".png", ".webp", ".gif", ".heic"];
  const extension = `.${file.name.split(".").at(-1)}`.toLowerCase();
  if (file.size > 15 * 1024 * 1024) throw new Error("Client visitation images must be 15 MB or smaller.");
  if (!supportedExtensions.includes(extension)) {
    throw new Error("Choose JPG, JPEG, PNG, WebP, GIF, or HEIC images.");
  }
  return transfers.send(file, "visitations", null, onProgress, organizationUnitId);
}

visitationForm.addEventListener("submit", async (event) => {
  event.preventDefault();
  const button = document.querySelector("#visitation-save-button");
  if (button.disabled) return;
  const files = Array.from(visitationImageInput.files || []);
  const pendingUploads = [];
  const organizationUnitId = Number(visitationUnit.value);
  visitationForm.setAttribute("aria-busy", "true");
  updateEntryControls(visitationUnit);
  showMessage(visitationFormMessage, "");
  try {
    if (!files.length || files.length > 10) throw new Error("Choose between 1 and 10 proof images.");
    for (let index = 0; index < files.length; index += 1) {
      const file = files[index];
      showMessage(visitationUploadSummary, `Uploading image ${index + 1} of ${files.length}…`);
      pendingUploads.push(await uploadVisitationImageFile(file, organizationUnitId, (percent) => {
        showMessage(visitationUploadSummary, `Uploading image ${index + 1} of ${files.length} (${percent}%)…`);
      }));
    }
    const result = await submission("/api/visitations","POST",{organizationUnitId, attachments:pendingUploads});
    files.forEach(file => transfers.forget(file));
    visitationForm.reset();
    showMessage(visitationUploadSummary, "");
    showMessage(visitationFormMessage, `Proof uploaded with ${result.attachments} image(s).`);
    await synchronize("visitations",result.id);
  } catch (error) {
    showMessage(visitationFormMessage,error.message,true);
    if (error.status === 403) loadEntryUnits();
  } finally {
    visitationForm.removeAttribute("aria-busy");
    updateEntryControls(visitationUnit);
    showMessage(visitationUploadSummary, "");
  }
});

async function loadVisitationData() {
  await loadVisitations();
}

document.querySelector("#visitation-refresh-button").addEventListener("click", () => {
  loadEntryUnits();
  loadVisitationData();
});
visitationAreaFilter.addEventListener("change", updateVisitationBranchOptions);
visitationFilterForm.addEventListener("submit", async (event) => {
  event.preventDefault();
  const loaded = await loadVisitations();
  if (loaded && !document.querySelector("#visitation-list .empty-state")) {
    showMessage(
      visitationFilterMessage,
      `${visitationCountOutput.textContent} matching proof upload(s) previewed below.`
    );
  }
});
document.querySelector("#visitation-filter-clear").addEventListener("click", async () => {
  visitationFilterForm.reset();
  updateVisitationBranchOptions();
  const loaded = await loadVisitations();
  if (loaded) showMessage(visitationFilterMessage, "Filters cleared.");
});

loginForm.addEventListener("submit", async (event) => {
  event.preventDefault();
  const button = document.querySelector("#login-button");
  if (button.disabled) return;
  button.disabled = true;
  showMessage(loginMessage, "");
  try {
    const { user } = await api("/api/auth/login", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        username: loginForm.elements.username.value,
        password: loginForm.elements.password.value
      })
    });
    loginForm.reset();
    setLoginPasswordVisibility(false);
    if (user.mustChangePassword) {
      loginForm.hidden = true;
      passwordChangeForm.hidden = false;
      document.querySelector("#login-title").textContent = "Create your new password";
      document.querySelector(".login-copy").textContent = "Your administrator gave you a temporary password. Set a new password to continue.";
      document.querySelector("#first-password").focus();
      return;
    }
    await openWorkspace(user);
  } catch (error) {
    showMessage(loginMessage, error.message, true);
  } finally {
    button.disabled = false;
  }
});

function setLoginPasswordVisibility(isVisible) {
  loginPassword.type = isVisible ? "text" : "password";
  loginPasswordToggle.setAttribute("aria-pressed", String(isVisible));
  loginPasswordToggle.setAttribute("aria-label", isVisible ? "Hide password" : "Show password");
}

loginPasswordToggle.addEventListener("click", () => {
  setLoginPasswordVisibility(loginPassword.type !== "text");
});

async function signOut() {
  try {
    await api("/api/auth/logout", { method: "POST" });
    setAuthenticated(null);
    loginForm.elements.username.focus();
    showMessage(loginMessage, "You have been signed out.");
  } catch (error) {
    window.alert(error.message);
  }
}

document.querySelector("#account-signout-button").addEventListener("click", signOut);

function fillSelect(select, options, blankLabel) {
  select.replaceChildren();
  if (blankLabel) {
    const blank = makeElement("option", "", blankLabel);
    blank.value = "";
    select.append(blank);
  }
  for (const item of options) {
    const option = makeElement("option", "", item.label);
    option.value = String(item.value);
    select.append(option);
  }
}

function renderExportFilters() {
  const groupSelect = document.querySelector("#filter-group");
  const selectedGroup = groupSelect.value;
  const groupOptions = appState.groups.map((group) => ({ label: group.name, value: group.id }));
  fillSelect(groupSelect, groupOptions, "All groups");
  if (groupOptions.some((group) => String(group.value) === selectedGroup)) groupSelect.value = selectedGroup;
  updateEnteredByOptions();
  const particularsSelect = document.querySelector("#filter-particular-category");
  const selectedParticular = particularsSelect.value;
  const particularsOptions = appState.particulars.map((item) => ({ label: item.label, value: item.label }));
  fillSelect(particularsSelect, particularsOptions, "All particulars");
  if (particularsOptions.some((item) => item.value === selectedParticular)) {
    particularsSelect.value = selectedParticular;
  }
  document.querySelector("#filter-group-wrap").hidden = !userHas("receipts:read_all");
  document.querySelector("#filter-user-wrap").hidden = !userHas("receipts:read_all");
  const container = document.querySelector("#custom-filters");
  container.replaceChildren();
  for (const field of appState.fields) {
    const wrapper = makeElement("div");
    const label = makeElement("label", "", `${field.label} contains`);
    label.htmlFor = `filter-field-${field.id}`;
    const control = createCustomControl({ ...field, required: false });
    control.id = `filter-field-${field.id}`;
    control.dataset.filterFieldId = String(field.id);
    control.removeAttribute("data-custom-field-id");
    control.required = false;
    if (control.tagName === "SELECT") {
      control.options[0].textContent = "Any value";
    } else if (control.type !== "date") {
      control.placeholder = "Any value";
    }
    wrapper.append(label, control);
    container.append(wrapper);
  }
}

function updateEnteredByOptions() {
  const userSelect = document.querySelector("#filter-user");
  const selectedUser = userSelect.value;
  const groupId = document.querySelector("#filter-group").value;
  const userOptions = appState.users
    .filter((user) => user.active && (!groupId || String(user.groupId) === groupId))
    .map((user) => ({ label: `${user.displayName} (${user.username})`, value: user.id }));
  fillSelect(userSelect, userOptions, "All users");
  if (userOptions.some((user) => String(user.value) === selectedUser)) userSelect.value = selectedUser;
}

document.querySelector("#filter-group").addEventListener("change", updateEnteredByOptions);

async function loadWorkspaceData() {
  const [particularsResponse, {fields}] = await Promise.all([api("/api/particulars"), api("/api/fields"), loadEntryUnits()]);
  appState.particulars = particularsResponse.particulars;
  renderParticularsSelect();
  appState.fields = fields;
  renderReceiptFields();
  await loadReceipts();

  if (userHas("users:manage") || userHas("receipts:export") || userHas("groups:manage")) {
    appState.groups = (await api("/api/groups")).groups;
  }
  fillSelect(
    document.querySelector("#user-group"),
    appState.groups.map((group) => ({ label: group.name, value: group.id }))
  );
  if (userHas("receipts:read_all") && userHas("receipts:export")) {
    const usersResponse = await api("/api/users/directory");
    appState.users = usersResponse.users;
  } else {
    appState.users = [];
  }
  renderExportFilters();
}

async function openWorkspace(user) {
  setAuthenticated(user);
  const attachment = new URLSearchParams(location.search).get("receiptAttachment");
  if (/^\d+$/.test(attachment)) {
    history.replaceState(null,"","/index.html");
    window.location.assign("/api/receipts/" + attachment + "/image");
  }
  dateInput.value = localDateString();
  await loadWorkspaceData();
  if (appState.module === "visitation") await loadVisitationData();
}

async function restoreSession() {
  try {
    const { user } = await api("/api/auth/me");
    if (user.mustChangePassword) {
      loginForm.hidden = true;
      passwordChangeForm.hidden = false;
      document.querySelector("#login-title").textContent = "Create your new password";
      document.querySelector(".login-copy").textContent = "Your administrator gave you a temporary password. Set a new password to continue.";
      return;
    }
    await openWorkspace(user);
  } catch (error) {
    if (error.message !== "Sign in to continue.") showMessage(loginMessage, error.message, true);
    setAuthenticated(null);
  }
}

document.querySelector("#export-button").addEventListener("click", async () => {
  const params = buildFilterQuery();
  const button = document.querySelector("#export-button");
  button.disabled = true;
  showMessage(exportMessage, "");
  try {
    const link = makeElement("a");
    link.href = "/api/receipts/export.xlsx?" + params;
    link.download = "receipts-" + localDateString() + ".xlsx";
    document.body.append(link);
    link.click();
    link.remove();
    showMessage(exportMessage,"Preparing filtered Excel workbook…");
  } catch (error) {
    showMessage(exportMessage, error.message, true);
  } finally {
    button.disabled = false;
  }
});

document.querySelector("#clear-filters").addEventListener("click", async () => {
  document.querySelector("#export-filter-form").reset();
  updateEnteredByOptions();
  await loadReceipts(false);
  showMessage(exportMessage, "Filters cleared.");
});

document.querySelector("#preview-filters").addEventListener("click", async () => {
  await loadReceipts(true);
  if (!document.querySelector("#receipt-list .empty-state")) {
    showMessage(exportMessage, `${countOutput.textContent} matching receipt(s) previewed above.`);
  }
});

document.querySelector("#refresh-button").addEventListener("click", () => {
  loadEntryUnits();
  loadReceipts(userHas("receipts:export"));
});

function showAdminPanes() {
  if (!appState.user) return;
  const visibleModules = [];
  if (userHas("users:manage")) visibleModules.push("users");
  if (userHas("groups:manage")) visibleModules.push("groups");
  if (userHas("fields:manage")) visibleModules.push("fields");
  if (userHas("particulars:manage")) visibleModules.push("particulars");
  if (userHas("users:manage")) visibleModules.push("onedrive");
  if (userHas("users:manage")) visibleModules.push("organization");
  if (userHas("visitations:settings_manage")) visibleModules.push("visitation");
  if (appState.adminModule && !visibleModules.includes(appState.adminModule)) appState.adminModule = null;
  document.querySelector("#admin-module-home").hidden = Boolean(appState.adminModule);
  for (const button of document.querySelectorAll("[data-admin-open]")) {
    button.hidden = !visibleModules.includes(button.dataset.adminOpen);
  }
  for (const pane of document.querySelectorAll(".admin-pane")) {
    pane.hidden = pane.dataset.adminModule !== appState.adminModule;
  }
  for (const button of document.querySelectorAll(".admin-sidebar-link")) {
    const isCurrent = button.dataset.adminOpen === appState.adminModule ||
      (!button.dataset.adminOpen && !appState.adminModule);
    button.classList.toggle("is-active", isCurrent);
    if (isCurrent) button.setAttribute("aria-current", "page");
    else button.removeAttribute("aria-current");
  }
}

document.querySelectorAll("[data-admin-open]").forEach((button) => {
  button.addEventListener("click", () => {
    appState.adminModule = button.dataset.adminOpen;
    showAdminPanes();
    const adminLoaders = {users:loadUsers,groups:loadGroups,fields:loadAdminFields,particulars:loadAdminParticulars};
    const loader = adminLoaders[button.dataset.adminOpen];
    if (loader) loader().catch(error => window.alert(error.message));
    if (button.dataset.adminOpen === "onedrive") loadOneDriveStatus();
    if (button.dataset.adminOpen === "visitation") loadAdminVisitationSettings();
    if (button.dataset.adminOpen === "organization") loadAdminOrganization();
  });
});

async function loadAdminVisitationSettings() {
  const statusElement = document.querySelector("#visitation-folder-status");
  const connectButton = document.querySelector("#visitation-storage-connect-button");
  try {
    const settings = await api("/api/admin/visitations/settings");
    if (!settings.configured) {
      showMessage(statusElement, "Setup required: Microsoft credentials are not configured on the server.");
      connectButton.disabled = true;
      return;
    }
    connectButton.disabled = false;
    connectButton.textContent = settings.connected ? "Switch proof OneDrive" : "Connect proof OneDrive";
    showMessage(statusElement, settings.connected
      ? `Connected to ${settings.storageAccountEmail}. New proof images will use this separate OneDrive account.`
      : "Not connected. Connect the dedicated OneDrive account for client-visitation proofs.");
  } catch (error) {
    connectButton.disabled = true;
    showMessage(statusElement, error.message, true);
  }
}

document.querySelector("#visitation-storage-connect-button").addEventListener("click", () => {
  window.location.href = "/api/admin/visitations/connect";
});

document.querySelectorAll("[data-admin-home]").forEach((button) => {
  button.addEventListener("click", () => {
    appState.adminModule = null;
    showAdminPanes();
  });
});

function organizationUnitLabel(unit) {
  const unitsById = new Map(appState.organization.units.map((item) => [item.id, item]));
  const path = [];
  let current = unit;
  while (current) {
    path.unshift(current.name);
    current = current.parentId === null ? null : unitsById.get(current.parentId);
  }
  return path.join(" / ");
}

function renderOrganizationParentOptions() {
  const type = document.querySelector("#organization-unit-type").value;
  const parentType = type === "area" ? "head_office" : "area";
  const options = appState.organization.units
    .filter((unit) => unit.type === parentType)
    .map((unit) => ({ label: organizationUnitLabel(unit), value: unit.id }));
  fillSelect(document.querySelector("#organization-parent"), options, "Select a parent unit");
}

function renderOrganizationTree() {
  const tree = document.querySelector("#organization-tree");
  tree.replaceChildren();
  const childrenByParent = new Map();
  for (const unit of appState.organization.units) {
    if (unit.parentId === null) continue;
    const children = childrenByParent.get(unit.parentId) || [];
    children.push(unit);
    childrenByParent.set(unit.parentId, children);
  }
  const renderChildren = (parentId, container) => {
    const children = childrenByParent.get(parentId) || [];
    for (const unit of children) {
      const node = makeElement("div", `organization-tree-node organization-${unit.type}`);
      const row = makeElement("div", "organization-tree-row");
      row.append(makeElement("span", "organization-unit-type", unit.type === "area" ? "Area" : "Branch"));
      row.append(makeElement("strong", "", unit.name));
      const actions = makeElement("div", "organization-unit-actions");
      const rename = makeElement("button", "table-action", "Rename");
      rename.type = "button";
      rename.addEventListener("click", async () => {
        const name = window.prompt(`Rename ${unit.type}:`, unit.name);
        if (name === null || !name.trim()) return;
        try {
          await api(`/api/admin/organization/units/${unit.id}`, {
            method: "PATCH",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ name })
          });
          if (!await loadAdminOrganization()) return;
          showMessage(document.querySelector("#organization-unit-message"), "Organization unit renamed.");
        } catch (error) {
          showMessage(document.querySelector("#organization-unit-message"), error.message, true);
        }
      });
      const remove = makeElement("button", "table-action danger", "Remove");
      remove.type = "button";
      remove.addEventListener("click", async () => {
        if (!window.confirm(`Remove "${unit.name}"? Units with assigned users or records cannot be removed.`)) return;
        try {
          await api(`/api/admin/organization/units/${unit.id}`, { method: "DELETE" });
          if (!await loadAdminOrganization()) return;
          showMessage(document.querySelector("#organization-unit-message"), "Organization unit removed.");
        } catch (error) {
          showMessage(document.querySelector("#organization-unit-message"), error.message, true);
        }
      });
      actions.append(rename, remove);
      row.append(actions);
      node.append(row);
      if (childrenByParent.has(unit.id)) {
        const nested = makeElement("div", "organization-tree-children");
        renderChildren(unit.id, nested);
        node.append(nested);
      }
      container.append(node);
    }
  };
  const headOffice = appState.organization.units.find((unit) => unit.type === "head_office");
  if (!headOffice) {
    tree.append(makeElement("p", "organization-empty", "Head Office is not available."));
    return;
  }
  const root = makeElement("div", "organization-tree-root");
  root.append(makeElement("strong", "", headOffice.name));
  tree.append(root);
  renderChildren(headOffice.id, tree);
}

function renderOrganizationPrimaryOptions(selectedId = "") {
  const selectedIds = [...document.querySelectorAll("#organization-unit-list input:checked")]
    .map((checkbox) => Number(checkbox.value));
  const options = appState.organization.units
    .filter((unit) => selectedIds.includes(unit.id))
    .map((unit) => ({ label: organizationUnitLabel(unit), value: unit.id }));
  const select = document.querySelector("#organization-primary-unit");
  fillSelect(select, options, "Select primary unit");
  if (options.some((option) => String(option.value) === String(selectedId))) {
    select.value = String(selectedId);
  } else if (options.length) {
    select.value = String(options[0].value);
  }
}

function renderOrganizationAssignments(userId) {
  const user = appState.organization.users.find((item) => String(item.id) === String(userId));
  const unitList = document.querySelector("#organization-unit-list");
  unitList.replaceChildren();
  for (const unit of appState.organization.units) {
    const label = makeElement("label", "organization-unit-option");
    const checkbox = makeElement("input");
    checkbox.type = "checkbox";
    checkbox.value = String(unit.id);
    checkbox.checked = Boolean(user?.unitIds.includes(unit.id));
    checkbox.addEventListener("change", () => {
      renderOrganizationPrimaryOptions(document.querySelector("#organization-primary-unit").value);
    });
    label.append(checkbox, makeElement("span", "", organizationUnitLabel(unit)));
    unitList.append(label);
  }
  renderOrganizationPrimaryOptions(user?.primaryUnitId ?? "");
}

function renderAdminOrganization() {
  const userSelect = document.querySelector("#organization-user");
  const selectedUserId = userSelect.value || String(appState.organization.users[0]?.id || "");
  fillSelect(userSelect, appState.organization.users.map((user) => ({
    label: `${user.displayName} · ${user.groupName}`,
    value: user.id
  })), "Select a user");
  if (appState.organization.users.some((user) => String(user.id) === selectedUserId)) {
    userSelect.value = selectedUserId;
  }
  renderOrganizationParentOptions();
  renderOrganizationTree();
  renderOrganizationAssignments(userSelect.value);
}

async function loadAdminOrganization() {
  try {
    appState.organization = await api("/api/admin/organization");
    renderAdminOrganization();
    return true;
  } catch (error) {
    showMessage(document.querySelector("#organization-assignment-message"), error.message, true);
    return false;
  }
}

document.querySelector("#organization-unit-type").addEventListener("change", renderOrganizationParentOptions);
document.querySelector("#organization-user").addEventListener("change", (event) => {
  renderOrganizationAssignments(event.currentTarget.value);
});
document.querySelector("#organization-unit-form").addEventListener("submit", async (event) => {
  event.preventDefault();
  const button = event.currentTarget.querySelector("button[type=submit]");
  button.disabled = true;
  showMessage(document.querySelector("#organization-unit-message"), "");
  try {
    await api("/api/admin/organization/units", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        name: document.querySelector("#organization-unit-name").value,
        type: document.querySelector("#organization-unit-type").value,
        parentId: Number(document.querySelector("#organization-parent").value)
      })
    });
    document.querySelector("#organization-unit-name").value = "";
    if (!await loadAdminOrganization()) return;
    showMessage(document.querySelector("#organization-unit-message"), "Organization unit added.");
  } catch (error) {
    showMessage(document.querySelector("#organization-unit-message"), error.message, true);
  } finally {
    button.disabled = false;
  }
});
document.querySelector("#organization-assignment-form").addEventListener("submit", async (event) => {
  event.preventDefault();
  const button = event.currentTarget.querySelector("button[type=submit]");
  const unitIds = [...document.querySelectorAll("#organization-unit-list input:checked")]
    .map((checkbox) => Number(checkbox.value));
  button.disabled = true;
  showMessage(document.querySelector("#organization-assignment-message"), "");
  try {
    await api(`/api/admin/organization/users/${document.querySelector("#organization-user").value}/units`, {
      method: "PUT",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        unitIds,
        primaryUnitId: Number(document.querySelector("#organization-primary-unit").value)
      })
    });
    if (!await loadAdminOrganization()) return;
    showMessage(document.querySelector("#organization-assignment-message"), "User organization assignments saved.");
  } catch (error) {
    showMessage(document.querySelector("#organization-assignment-message"), error.message, true);
  } finally {
    button.disabled = false;
  }
});

async function loadUsers() {
  const { users } = await api("/api/admin/users");
  appState.users = users;
  const bodyElement = document.querySelector("#users-table-body");
  bodyElement.replaceChildren();
  for (const user of users) {
    const row = document.createElement("tr");
    row.append(
      makeElement("td", "", user.displayName),
      makeElement("td", "", user.username),
      makeElement("td", "", user.groupName)
    );
    const statusCell = makeElement("td");
    statusCell.append(makeElement("span", `status-badge${user.active ? "" : " inactive"}`, user.active ? "Active" : "Disabled"));
    row.append(statusCell);
    const actionCell = makeElement("td");
    const edit = makeElement("button", "table-action", "Edit");
    edit.type = "button";
    edit.addEventListener("click", () => beginEditUser(user));
    actionCell.append(edit);
    if (user.id !== appState.user.id) {
      const toggle = makeElement("button", `table-action${user.active ? " danger" : ""}`, user.active ? "Disable" : "Enable");
      toggle.type = "button";
      toggle.addEventListener("click", () => toggleUser(user));
      actionCell.append(toggle);
      const remove = makeElement("button", "table-action danger", "Delete");
      remove.type = "button";
      remove.addEventListener("click", () => deleteUser(user));
      actionCell.append(remove);
    }
    row.append(actionCell);
    bodyElement.append(row);
  }
}

async function loadGroups() {
  const [groupsResponse, permissionResponse] = await Promise.all([
    api("/api/groups"),
    api("/api/admin/permissions")
  ]);
  appState.groups = groupsResponse.groups;
  appState.permissions = permissionResponse.permissions;
  const selector = document.querySelector("#user-group");
  const current = selector.value;
  fillSelect(selector, appState.groups.map((group) => ({ label: group.name, value: group.id })));
  if (current) selector.value = current;
  renderExportFilters();
  renderPermissionOptions();
  renderGroups();
}

function renderGroups() {
  const list = document.querySelector("#groups-list");
  list.replaceChildren();
  for (const group of appState.groups) {
    const card = makeElement("div", "group-card");
    card.append(
      makeElement("strong", "", group.name),
      makeElement("span", "", `${group.userCount} active user${group.userCount === 1 ? "" : "s"} · ${group.permissions.length} permissions`)
    );
    const edit = makeElement("button", "table-action", "Edit permissions");
    edit.type = "button";
    edit.addEventListener("click", () => beginEditGroup(group));
    card.append(edit);
    if (!group.isSystem) {
      const remove = makeElement("button", "table-action danger", "Delete");
      remove.type = "button";
      remove.addEventListener("click", () => deleteGroup(group));
      card.append(remove);
    }
    list.append(card);
  }
}

function renderPermissionOptions(selected = []) {
  const list = document.querySelector("#permission-list");
  list.replaceChildren();
  for (const permission of appState.permissions) {
    const label = makeElement("label", "permission-option");
    const checkbox = makeElement("input");
    checkbox.type = "checkbox";
    checkbox.name = "permissions";
    checkbox.value = permission.key;
    checkbox.checked = selected.includes(permission.key);
    label.append(checkbox, document.createTextNode(permission.label));
    list.append(label);
  }
  updateSelectAllPermissionsState();
}

function updateSelectAllPermissionsState() {
  const selectAll = document.querySelector("#permission-select-all");
  const checkboxes = [...document.querySelectorAll("#permission-list input[name='permissions']")];
  const selectedCount = checkboxes.filter((checkbox) => checkbox.checked).length;
  selectAll.checked = checkboxes.length > 0 && selectedCount === checkboxes.length;
  selectAll.indeterminate = selectedCount > 0 && selectedCount < checkboxes.length;
  selectAll.disabled = checkboxes.length === 0;
}

document.querySelector("#permission-select-all").addEventListener("change", (event) => {
  const checked = event.currentTarget.checked;
  document.querySelectorAll("#permission-list input[name='permissions']").forEach((checkbox) => {
    checkbox.checked = checked;
  });
  updateSelectAllPermissionsState();
});
document.querySelector("#permission-list").addEventListener("change", updateSelectAllPermissionsState);

function groupPayload() {
  return {
    name: document.querySelector("#group-name").value,
    description: document.querySelector("#group-description").value,
    permissions: [...document.querySelectorAll("#permission-list input:checked")].map((input) => input.value)
  };
}

function resetGroupForm() {
  appState.editingGroupId = null;
  document.querySelector("#group-form").reset();
  document.querySelector("#group-edit-id").value = "";
  document.querySelector("#group-submit").textContent = "Create group";
  document.querySelector("#group-cancel").hidden = true;
  document.querySelector("#group-delete").hidden = true;
  renderPermissionOptions();
  showMessage(document.querySelector("#group-message"), "");
}

function beginEditGroup(group) {
  appState.editingGroupId = group.id;
  document.querySelector("#group-edit-id").value = String(group.id);
  document.querySelector("#group-name").value = group.name;
  document.querySelector("#group-description").value = group.description;
  document.querySelector("#group-submit").textContent = "Save group";
  document.querySelector("#group-cancel").hidden = false;
  document.querySelector("#group-delete").hidden = group.isSystem;
  renderPermissionOptions(group.permissions);
  showMessage(document.querySelector("#group-message"), group.isSystem ? "Default group: edit its permissions, but it cannot be deleted." : "");
}

document.querySelector("#group-form").addEventListener("submit", async (event) => {
  event.preventDefault();
  const editingId = appState.editingGroupId;
  try {
    await api(editingId ? `/api/admin/groups/${editingId}` : "/api/admin/groups", {
      method: editingId ? "PUT" : "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(groupPayload())
    });
    await loadGroups();
    resetGroupForm();
    showMessage(document.querySelector("#group-message"), editingId ? "Group updated." : "Group created.");
    if (editingId && appState.user.groupId === editingId) {
      const { user } = await api("/api/auth/me");
      await openWorkspace(user);
    }
  } catch (error) {
    showMessage(document.querySelector("#group-message"), error.message, true);
  }
});
document.querySelector("#group-cancel").addEventListener("click", resetGroupForm);
document.querySelector("#group-delete").addEventListener("click", async () => {
  const groupId = appState.editingGroupId;
  const group = appState.groups.find((item) => item.id === groupId);
  if (!group || !window.confirm(`Delete the "${group.name}" group?`)) return;
  try {
    await api(`/api/admin/groups/${groupId}`, { method: "DELETE" });
    await loadGroups();
    resetGroupForm();
  } catch (error) {
    showMessage(document.querySelector("#group-message"), error.message, true);
  }
});

function beginEditUser(user) {
  appState.editingUserId = user.id;
  document.querySelector("#user-edit-id").value = String(user.id);
  document.querySelector("#user-display-name").value = user.displayName;
  document.querySelector("#user-username").value = user.username;
  document.querySelector("#user-group").value = String(user.groupId);
  const password = document.querySelector("#user-password");
  password.value = "";
  password.required = false;
  password.placeholder = "Leave blank to keep current password; a reset requires a new password";
  document.querySelector("#user-password-label").textContent = "Reset password";
  document.querySelector("#user-submit").textContent = "Save changes";
  document.querySelector("#user-cancel").hidden = false;
  showMessage(document.querySelector("#user-message"), `Editing ${user.displayName}.`);
}

function resetUserForm() {
  appState.editingUserId = null;
  document.querySelector("#user-form").reset();
  document.querySelector("#user-edit-id").value = "";
  const password = document.querySelector("#user-password");
  password.required = true;
  password.placeholder = "At least 10 characters";
  document.querySelector("#user-password-label").textContent = "Password";
  document.querySelector("#user-submit").textContent = "Create user";
  document.querySelector("#user-cancel").hidden = true;
  showMessage(document.querySelector("#user-message"), "");
}

passwordChangeForm.addEventListener("submit", async (event) => {
  event.preventDefault();
  const password = passwordChangeForm.elements.password.value;
  const confirmation = passwordChangeForm.elements.confirmPassword.value;
  if (password !== confirmation) {
    showMessage(passwordChangeMessage, "The passwords do not match.", true);
    return;
  }
  const button = document.querySelector("#first-password-submit");
  button.disabled = true;
  showMessage(passwordChangeMessage, "");
  try {
    const { username } = await api("/api/auth/change-password", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ password })
    });
    passwordChangeForm.reset();
    passwordChangeForm.hidden = true;
    loginForm.hidden = false;
    document.querySelector("#login-title").textContent = "Sign in to your workspace";
    document.querySelector(".login-copy").textContent = "Enter the username and password provided by your system administrator.";
    loginForm.elements.username.value = username;
    loginForm.elements.password.focus();
    showMessage(loginMessage, "Your password has been updated. Sign in with your new password.");
  } catch (error) {
    showMessage(passwordChangeMessage, error.message, true);
  } finally {
    button.disabled = false;
  }
});

document.querySelector("#first-password-signout").addEventListener("click", async () => {
  try {
    await api("/api/auth/logout", { method: "POST" });
    passwordChangeForm.reset();
    passwordChangeForm.hidden = true;
    loginForm.hidden = false;
    document.querySelector("#login-title").textContent = "Sign in to your workspace";
    document.querySelector(".login-copy").textContent = "Enter the username and password provided by your system administrator.";
    loginForm.elements.username.focus();
    showMessage(passwordChangeMessage, "");
  } catch (error) {
    showMessage(passwordChangeMessage, error.message, true);
  }
});

document.querySelector("#user-form").addEventListener("submit", async (event) => {
  event.preventDefault();
  const editingId = appState.editingUserId;
  const payload = {
    displayName: document.querySelector("#user-display-name").value,
    username: document.querySelector("#user-username").value,
    groupId: Number(document.querySelector("#user-group").value),
    password: document.querySelector("#user-password").value
  };
  try {
    const result = await api(editingId ? `/api/admin/users/${editingId}` : "/api/admin/users", {
      method: editingId ? "PUT" : "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload)
    });
    if (result.signedOut) {
      resetUserForm();
      setAuthenticated(null);
      loginForm.elements.username.value = payload.username;
      showMessage(loginMessage, "Your password was reset. Sign in with the temporary password, then set your own password.");
      return;
    }
    resetUserForm();
    await loadUsers();
    if (userHas("receipts:read_all") && userHas("receipts:export")) renderExportFilters();
    const message = editingId && payload.password
      ? "Password reset. The user must set a new password at next sign-in; all existing sessions were signed out."
      : editingId ? "User updated." : "User account created.";
    showMessage(document.querySelector("#user-message"), message);
  } catch (error) {
    showMessage(document.querySelector("#user-message"), error.message, true);
  }
});
document.querySelector("#user-cancel").addEventListener("click", resetUserForm);

document.querySelector("#user-template-download").addEventListener("click", async () => {
  const button = document.querySelector("#user-template-download");
  button.disabled = true;
  showMessage(document.querySelector("#bulk-user-message"), "");
  try {
    const response = await fetch("/api/admin/users/template.xlsx");
    if (!response.ok) throw new Error((await response.json()).error || "Could not download the template.");
    const url = URL.createObjectURL(await response.blob());
    const link = makeElement("a");
    link.href = url;
    link.download = "user-upload-template.xlsx";
    document.body.append(link);
    link.click();
    link.remove();
    URL.revokeObjectURL(url);
  } catch (error) {
    showMessage(document.querySelector("#bulk-user-message"), error.message, true);
  } finally {
    button.disabled = false;
  }
});

document.querySelector("#bulk-user-form").addEventListener("submit", async (event) => {
  event.preventDefault();
  const fileInput = document.querySelector("#bulk-user-file");
  const file = fileInput.files[0];
  if (!file) return;
  const button = document.querySelector("#bulk-user-submit");
  const message = document.querySelector("#bulk-user-message");
  const resultsTable = document.querySelector("#bulk-user-results");
  button.disabled = true;
  resultsTable.hidden = true;
  resultsTable.querySelector("tbody").replaceChildren();
  showMessage(message, "Uploading and validating users…");
  try {
    const response = await fetch("/api/admin/users/bulk", {
      method: "POST",
      headers: { "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" },
      body: file
    });
    const result = await readJson(response);
    showMessage(message, `Created ${result.created} user(s); skipped ${result.skipped} row(s). Temporary passwords are not retained.`);
    const tbody = resultsTable.querySelector("tbody");
    for (const row of result.results) {
      const tr = makeElement("tr");
      for (const value of [row.row, row.username, row.status, row.message]) {
        tr.append(makeElement("td", "", String(value)));
      }
      tbody.append(tr);
    }
    resultsTable.hidden = false;
    fileInput.value = "";
    await loadUsers();
    if (userHas("receipts:read_all") && userHas("receipts:export")) {
      const usersResponse = await api("/api/users/directory");
      appState.users = usersResponse.users;
      renderExportFilters();
    }
  } catch (error) {
    showMessage(message, error.message, true);
  } finally {
    button.disabled = false;
  }
});

async function toggleUser(user) {
  if (user.active && !window.confirm(`Disable ${user.displayName}'s account? They will be signed out.`)) return;
  try {
    await api(`/api/admin/users/${user.id}`, {
      method: "PUT",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        displayName: user.displayName,
        username: user.username,
        groupId: user.groupId,
        active: !user.active
      })
    });
    await loadUsers();
    if (userHas("receipts:read_all") && userHas("receipts:export")) renderExportFilters();
    showMessage(
      document.querySelector("#user-message"),
      `Account ${user.active ? "disabled" : "enabled"}; existing sessions were signed out.`
    );
  } catch (error) {
    showMessage(document.querySelector("#user-message"), error.message, true);
  }
}

async function deleteUser(user) {
  if (!window.confirm(`Permanently delete ${user.displayName}'s account? Their receipt records will be retained and attributed to a former user.`)) return;
  try {
    await api(`/api/admin/users/${user.id}`, { method: "DELETE" });
    await loadUsers();
    if (userHas("receipts:read_all") && userHas("receipts:export")) {
      const usersResponse = await api("/api/users/directory");
      appState.users = usersResponse.users;
      renderExportFilters();
    }
  } catch (error) {
    showMessage(document.querySelector("#user-message"), error.message, true);
  }
}

async function refreshParticularsOptions() {
  const { particulars } = await api("/api/particulars");
  appState.particulars = particulars;
  const selected = document.querySelector("#particulars").value;
  const activeSelection = particulars.some((item) => item.label === selected) ? selected : "";
  renderParticularsSelect(activeSelection);
  renderExportFilters();
}

async function loadAdminParticulars() {
  const { particulars } = await api("/api/admin/particulars");
  const bodyElement = document.querySelector("#particulars-table-body");
  bodyElement.replaceChildren();
  for (const item of particulars) {
    const row = makeElement("tr", item.active ? "" : "field-row-archived");
    row.append(makeElement("td", "", item.label));
    const status = makeElement("td");
    status.append(makeElement(
      "span",
      `status-badge${item.active ? "" : " inactive"}`,
      item.active ? "Active" : "Hidden"
    ));
    row.append(status);
    const actionCell = makeElement("td");
    const toggle = makeElement("button", "table-action", item.active ? "Hide" : "Show");
    toggle.type = "button";
    toggle.addEventListener("click", async () => {
      toggle.disabled = true;
      try {
        await api(`/api/admin/particulars/${item.id}`, {
          method: "PUT",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ active: !item.active })
        });
        await Promise.all([loadAdminParticulars(), refreshParticularsOptions()]);
      } catch (error) {
        showMessage(document.querySelector("#particulars-message"), error.message, true);
        toggle.disabled = false;
      }
    });
    actionCell.append(toggle);
    row.append(actionCell);
    bodyElement.append(row);
  }
}

document.querySelector("#particulars-form").addEventListener("submit", async (event) => {
  event.preventDefault();
  const input = document.querySelector("#particular-option-label");
  const button = event.currentTarget.querySelector("button[type=submit]");
  button.disabled = true;
  showMessage(document.querySelector("#particulars-message"), "");
  try {
    await api("/api/admin/particulars", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ label: input.value })
    });
    input.value = "";
    await Promise.all([loadAdminParticulars(), refreshParticularsOptions()]);
    showMessage(document.querySelector("#particulars-message"), "Particulars choice added.");
  } catch (error) {
    showMessage(document.querySelector("#particulars-message"), error.message, true);
  } finally {
    button.disabled = false;
  }
});

async function loadAdminFields() {
  const { fields } = await api("/api/admin/fields");
  const bodyElement = document.querySelector("#fields-table-body");
  bodyElement.replaceChildren();
  for (const field of fields) {
    const row = makeElement("tr", field.active ? "" : "field-row-archived");
    row.append(
      makeElement("td", "", field.label),
      makeElement("td", "", field.type === "select" ? `Dropdown (${field.options.length})` : field.type),
      makeElement("td", "", field.required ? "Yes" : "No")
    );
    const statusCell = makeElement("td");
    statusCell.append(makeElement("span", `status-badge${field.active ? "" : " inactive"}`, field.active ? "Active" : "Archived"));
    row.append(statusCell);
    const actionCell = makeElement("td");
    if (field.active) {
      const edit = makeElement("button", "table-action", "Edit");
      edit.type = "button";
      edit.addEventListener("click", () => beginEditField(field));
      const archive = makeElement("button", "table-action danger", "Archive");
      archive.type = "button";
      archive.addEventListener("click", () => archiveField(field));
      actionCell.append(edit, archive);
    } else {
      actionCell.textContent = "Values retained in receipt history";
    }
    row.append(actionCell);
    bodyElement.append(row);
  }
}

function updateFieldOptionsVisibility() {
  document.querySelector("#field-options-wrap").hidden = document.querySelector("#field-type").value !== "select";
}
document.querySelector("#field-type").addEventListener("change", updateFieldOptionsVisibility);

function resetFieldForm() {
  appState.editingFieldId = null;
  document.querySelector("#field-form").reset();
  document.querySelector("#field-edit-id").value = "";
  document.querySelector("#field-submit").textContent = "Add field";
  document.querySelector("#field-cancel").hidden = true;
  updateFieldOptionsVisibility();
  showMessage(document.querySelector("#field-message"), "");
}

function beginEditField(field) {
  appState.editingFieldId = field.id;
  document.querySelector("#field-edit-id").value = String(field.id);
  document.querySelector("#field-label").value = field.label;
  document.querySelector("#field-type").value = field.type;
  document.querySelector("#field-required").checked = field.required;
  document.querySelector("#field-options").value = field.options.join("\n");
  document.querySelector("#field-submit").textContent = "Save field";
  document.querySelector("#field-cancel").hidden = false;
  updateFieldOptionsVisibility();
  showMessage(document.querySelector("#field-message"), `Editing "${field.label}".`);
}

document.querySelector("#field-form").addEventListener("submit", async (event) => {
  event.preventDefault();
  const editingId = appState.editingFieldId;
  const payload = {
    label: document.querySelector("#field-label").value,
    type: document.querySelector("#field-type").value,
    required: document.querySelector("#field-required").checked,
    options: document.querySelector("#field-options").value.split("\n").map((option) => option.trim()).filter(Boolean)
  };
  try {
    await api(editingId ? `/api/admin/fields/${editingId}` : "/api/admin/fields", {
      method: editingId ? "PUT" : "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload)
    });
    resetFieldForm();
    const { fields } = await api("/api/fields");
    appState.fields = fields;
    renderReceiptFields();
    renderExportFilters();
    await loadAdminFields();
    showMessage(document.querySelector("#field-message"), editingId ? "Field updated." : "Custom receipt field added.");
  } catch (error) {
    showMessage(document.querySelector("#field-message"), error.message, true);
  }
});
document.querySelector("#field-cancel").addEventListener("click", resetFieldForm);

async function archiveField(field) {
  if (!window.confirm(`Archive "${field.label}"? Existing receipt values will be kept in Excel exports.`)) return;
  try {
    await api(`/api/admin/fields/${field.id}`, { method: "DELETE" });
    const { fields } = await api("/api/fields");
    appState.fields = fields;
    renderReceiptFields();
    renderExportFilters();
    await loadAdminFields();
  } catch (error) {
    showMessage(document.querySelector("#field-message"), error.message, true);
  }
}

window.addEventListener("pageshow",event => {
  if (event.persisted) window.location.reload();
});
dateInput.value = localDateString();
restoreSession();

if ("serviceWorker" in navigator) {
  window.addEventListener("load", () => {
    navigator.serviceWorker.register("/service-worker.js", {updateViaCache:"none"}).catch((error) => {
      console.error("Could not register offline app shell:", error);
    });
  });
}
