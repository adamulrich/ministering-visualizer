import * as pdfjsLib from "/vendor/pdfjs-dist/build/pdf.mjs";

pdfjsLib.GlobalWorkerOptions.workerSrc = "/vendor/pdfjs-dist/build/pdf.worker.mjs";
const spreadsheetLib = window.XLSX;

const state = {
  districts: [],
  unassignedMinisters: [],
  unassignedHouseholds: [],
  bucketViews: { minister: "not-ready", household: "not-ready" },
  bucketPanels: { minister: false, household: false },
  bucketFilters: { householdAssign: "all" },
  pdfLoaded: false,
  workbookLoaded: false,
  baseline: null,
  isDirty: false,
  filters: { search: "", district: "all", households: [], householdsAny: true, sort: "name", collapseHouseholds: false },
  nextId: 1,
};
let activeDrag = null;

const $ = (id) => document.getElementById(id);
const els = {
  diagram: $("diagram"),
  emptyState: $("empty-state"),
  pdfInput: $("pdf-input"),
  xlsxInput: $("xlsx-input"),
  progressInput: $("progress-input"),
  pdfDropzone: $("pdf-dropzone"),
  xlsxDropzone: $("xlsx-dropzone"),
  pdfStatus: $("pdf-status"),
  xlsxStatus: $("xlsx-status"),
  search: $("search-input"),
  district: $("district-filter"),
  householdFilter: $("household-filter"),
  householdFilterMenu: $("household-filter-menu"),
  householdFilterButton: $("household-filter-button"),
  householdFilterPopover: $("household-filter-popover"),
  householdSort: $("household-sort"),
  unassignedMinisters: $("unassigned-ministers"),
  unassignedHouseholds: $("unassigned-households"),
  toast: $("toast"),
  modalBackdrop: $("modal-backdrop"),
  modalTitle: $("modal-title"),
  modalCopy: $("modal-copy"),
  modalEditor: $("modal-editor"),
  modalConfirm: $("modal-confirm"),
  modalCancel: $("modal-cancel"),
  mapBackdrop: $("map-backdrop"),
  mapTitle: $("map-title"),
  mapStatus: $("map-status"),
  mapCounts: $("map-counts"),
  mapClose: $("map-close"),
  routeMap: $("route-map"),
  ministerSearch: $("minister-search"),
  householdSearch: $("household-search"),
  householdAssignFilter: $("household-assign-filter"),
  collapseHouseholds: $("collapse-households"),
  startingPdfButton: $("starting-pdf-button"),
  startingPdfInput: $("starting-pdf-input"),
  startingPdfStatus: $("starting-pdf-status"),
  comparisonBackdrop: $("comparison-backdrop"),
  comparisonSummary: $("comparison-summary"),
  comparisonSubtitle: $("comparison-subtitle"),
  comparisonActionList: $("comparison-action-list"),
  comparisonColumns: $("comparison-columns"),
  downloadActionsButton: $("download-actions-button"),
};

const uid = (prefix) => `${prefix}-${state.nextId++}-${Math.random().toString(36).slice(2, 7)}`;
const clean = (value) => String(value ?? "").replace(/\s+/g, " ").trim();
const esc = (value) => clean(value).replace(/[&<>"']/g, (char) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#039;" }[char]));
const initial = (value) => clean(value).split(/\s+/).filter(Boolean).slice(0, 2).map((part) => part[0]).join("").toUpperCase() || "?";
const normalize = (value) => clean(value).toLowerCase();
const deepClone = (value) => JSON.parse(JSON.stringify(value));
const matches = (value, search) => normalize(value).includes(normalize(search));
const memberDisplayName = (member) => clean(typeof member === "string" ? member : member?.name).replace(/\s+(Male|Female)\s+\d{1,2}\s+[A-Za-z]+$/i, "").trim();
function givenNameDisplay(value) {
  const name = memberDisplayName(value);
  if (!name) return "";
  if (name.includes(",")) return clean(name.split(",").slice(1).join(",")).replace(/\s+(?:Jr\.?|Sr\.?|II|III|IV)$/i, "");
  return clean(name.split(/\s+/)[0]);
}
function lastNameDisplay(value) {
  const name = memberDisplayName(value);
  if (!name) return "";
  return name.includes(",") ? clean(name.split(",")[0]) : clean(name.split(/\s+/).pop());
}
function firstInitialDisplay(value) { const initial = givenNameDisplay(value).charAt(0).toUpperCase(); return initial ? `${initial}.` : ""; }
function householdFirstNamesDisplay(household) {
  const memberNames = (household.members || []).map(givenNameDisplay).filter(Boolean);
  if (memberNames.length) return memberNames.join(" · ");
  return givenNameDisplay(household.name);
}
function uiHeadingName(person, kind) {
  if (kind === "household") {
    const lastName = lastNameDisplay(person.name);
    const headInitial = firstInitialDisplay(person.members?.[0]);
    if (lastName && headInitial) return `${lastName}, ${headInitial}`;
    if (lastName) return lastName;
  }
  const lastName = lastNameDisplay(person.name);
  const givenNames = givenNameDisplay(person.name);
  return lastName && givenNames ? `${lastName}, ${givenNames}` : clean(person.name);
}

function updateSaveStatus() {
  const status = $("save-status");
  if (!status) return;
  status.textContent = state.isDirty ? "Unsaved changes" : "Saved";
  status.classList.toggle("is-dirty", state.isDirty);
}

function markDirty() {
  state.isDirty = true;
  updateSaveStatus();
}

function toast(message, tone = "normal") {
  els.toast.textContent = message;
  els.toast.style.background = tone === "error" ? "#9c493e" : "#1e3832";
  els.toast.classList.add("show");
  clearTimeout(toast.timer);
  toast.timer = setTimeout(() => els.toast.classList.remove("show"), 3200);
}

function routeCount() { return state.districts.reduce((sum, district) => sum + district.routes.length, 0); }
function allRoutes() { return state.districts.flatMap((district) => district.routes); }
function allAssignedMinisters() { return allRoutes().flatMap((route) => route.ministers); }
function allAssignedHouseholds() { return allRoutes().flatMap((route) => route.households); }
function snapshotDistricts(districts) { return deepClone(Array.isArray(districts) ? districts : []); }
function baselineLabel() { return state.baseline?.sourceName || "starting PDF"; }
function updateBaselineStatus() {
  if (!els.startingPdfStatus) return;
  els.startingPdfStatus.textContent = state.baseline ? `${baselineLabel()} · ready to compare` : "No starting PDF";
  els.startingPdfStatus.classList.toggle("loaded", Boolean(state.baseline));
}
function ensureStableRouteIds() {
  const routeIds = new Set();
  state.districts.forEach((district) => {
    if (!district.id) district.id = uid("district");
    district.routes.forEach((route) => {
      const routeKey = clean(route.id);
      if (!routeKey || routeIds.has(routeKey)) route.id = uid("route");
      routeIds.add(clean(route.id));
    });
  });
}
function findRoute(routeId) {
  const key = clean(routeId);
  if (!key) return null;
  const routeById = allRoutes().find((route) => clean(route.id) === key);
  if (routeById) return routeById;
  // Compatibility for older rendered workbooks that used the display name as the drop key.
  return allRoutes().find((route) => clean(route.name) === key) || null;
}
function findDistrict(districtId) { const key = clean(districtId); return state.districts.find((district) => clean(district.id) === key); }
function routeDistrict(routeId) { const key = clean(routeId); return state.districts.find((district) => district.routes.some((route) => clean(route.id) === key)); }
function routeForItem(kind, itemId) {
  return allRoutes().find((route) => route[kind === "minister" ? "ministers" : "households"].some((item) => item.id === itemId));
}
function householdFilterValues(value) {
  if (Array.isArray(value)) return value.filter((item) => item && item !== "all").map(String);
  return value && value !== "all" ? [String(value)] : [];
}

function syncHouseholdFilterControl() {
  const selected = householdFilterValues(state.filters.households);
  const anyRoute = state.filters.householdsAny !== false;
  const controls = document.querySelectorAll("[data-household-filter]");
  controls.forEach((control) => {
    control.checked = control.dataset.householdFilter === "all" ? anyRoute : !anyRoute && selected.includes(control.dataset.householdFilter);
  });
  Array.from(els.householdFilter.options).forEach((option) => {
    option.selected = option.value === "all" ? anyRoute : !anyRoute && selected.includes(option.value);
  });
  els.householdFilterButton.textContent = anyRoute ? "Any route" : selected.length ? `${selected.length} selected` : "No routes";
}

function updateStats() {
  const routes = allRoutes();
  const ready = state.unassignedMinisters.filter((item) => item.ready).length + state.unassignedHouseholds.filter((item) => item.ready).length;
  $("stat-districts").textContent = state.districts.length;
  $("stat-routes").textContent = routes.length;
  $("stat-ministers").textContent = allAssignedMinisters().length;
  $("stat-households").textContent = allAssignedHouseholds().length;
  $("stat-ready").textContent = ready;
  $("unassigned-minister-count").textContent = state.unassignedMinisters.length;
  $("unassigned-household-count").textContent = state.unassignedHouseholds.length;
  $("minister-not-ready-count").textContent = state.unassignedMinisters.filter((item) => !item.ready).length;
  $("minister-ready-count").textContent = state.unassignedMinisters.filter((item) => item.ready).length;
  $("household-not-ready-count").textContent = state.unassignedHouseholds.filter((item) => !item.ready).length;
  $("household-ready-count").textContent = state.unassignedHouseholds.filter((item) => item.ready).length;
  const previous = state.filters.district || els.district.value;
  els.district.innerHTML = `<option value="all">All districts</option>${state.districts.map((district) => `<option value="${esc(district.id)}">${esc(district.name)}</option>`).join("")}`;
  els.district.value = state.districts.some((district) => clean(district.id) === clean(previous)) ? previous : "all";
  state.filters.district = els.district.value;
}

function visibleRoute(route, district) {
  const { search, district: districtFilter } = state.filters;
  const householdFilter = householdFilterValues(state.filters.households);
  if (districtFilter !== "all" && clean(district.id) !== clean(districtFilter)) return false;
  const count = route.households.length;
  if (state.filters.householdsAny === false && (!householdFilter.length || !householdFilter.includes(String(count)))) return false;
  if (!search) return true;
  return [route.name, district.name, ...route.ministers.map((item) => `${item.name} ${item.address || ""}`), ...route.households.flatMap((item) => [item.name, item.address, ...(item.members || []).map((member) => member.name)])].some((value) => matches(value, search));
}

function render() {
  ensureStableRouteIds();
  state.districts.forEach((district) => district.routes.forEach(refreshRouteName));
  updateStats();
  const hasData = Boolean(state.districts.length || state.unassignedMinisters.length || state.unassignedHouseholds.length);
  els.emptyState.classList.toggle("hidden", hasData);
  els.diagram.classList.toggle("hidden", !state.districts.length);
  renderBuckets();
  renderDiagram();
}

const householdAssignmentValues = ["Must", "Should", "Nice", "No"];
function assignmentSelectHtml(household) {
  const current = householdAssignmentValues.includes(household.assign) ? household.assign : "";
  const displayName = uiHeadingName(household, "household");
  return `<div class="assign-cell"><label class="visually-hidden" for="assign-${esc(household.id)}">Assign ${esc(displayName)}</label><select class="assign-select" id="assign-${esc(household.id)}" data-action="set-assign" data-id="${esc(household.id)}" aria-label="Assign ${esc(displayName)}"><option value="">—</option>${householdAssignmentValues.map((value) => `<option value="${value}" ${current === value ? "selected" : ""}>${value}</option>`).join("")}</select></div>`;
}

function personHtml(person, kind, options = {}) {
  const isHousehold = kind === "household";
  const displayName = uiHeadingName(person, kind);
  const meta = isHousehold ? "" : [person.age ? `Age ${person.age}` : "", person.address || ""].filter(Boolean).join(" · ");
  const moveButton = options.showMove ? `<button class="button-icon" title="Move to unassigned" data-action="move-unassigned" data-kind="${kind}" data-id="${esc(person.id)}">↗</button>` : "";
  const needsButton = isHousehold ? `<button class="button-icon needs-button ${person.highNeeds ? "is-active" : ""}" title="${person.highNeeds ? "Remove high needs flag" : "Mark high needs"}" data-action="toggle-needs" data-id="${esc(person.id)}">H</button>` : "";
  const keepButton = options.bucket ? `<button class="button-icon keep-unassigned-button ${person.keepUnassigned ? "is-active" : ""}" title="${person.keepUnassigned ? "Allow removal when absent from a refreshed list" : "Keep through refreshed unassigned lists"}" data-action="toggle-keep-unassigned" data-kind="${kind}" data-id="${esc(person.id)}">📌</button>` : "";
  const readinessButton = options.bucket ? `<button class="button-icon readiness-button ${person.ready ? "is-ready" : ""}" title="${person.ready ? "Move back to not ready" : "Mark ready for assignment"}" data-action="toggle-ready" data-kind="${kind}" data-id="${esc(person.id)}">${person.ready ? "↶" : "✓"}</button>` : "";
  const assignmentCell = isHousehold ? assignmentSelectHtml(person) : "";
  return `<div class="${isHousehold ? "household-row" : "person-row"} ${options.route ? "route-row" : ""}" draggable="true" data-drag-kind="${kind}" data-drag-id="${esc(person.id)}">
    <div class="avatar ${isHousehold ? "warm" : ""}">${initial(displayName)}</div>
    <div class="row-copy"><div class="row-name">${esc(displayName)}</div>${meta ? `<div class="row-meta">${esc(meta)}</div>` : ""}${isHousehold && householdFirstNamesDisplay(person) ? `<div class="household-members">${esc(householdFirstNamesDisplay(person))}</div>` : ""}</div>
    ${assignmentCell}
    <div class="household-flags">${needsButton}${keepButton}${readinessButton}${moveButton}</div>
  </div>`;
}

function renderBuckets() {
  const ministerView = state.bucketViews.minister;
  const householdView = state.bucketViews.household;
  const ministerQuery = normalize(els.ministerSearch.value);
  const householdQuery = normalize(els.householdSearch.value);
  const householdAssign = state.bucketFilters.householdAssign || "all";
  const ministerPanel = $("unassigned-ministers-panel");
  const householdPanel = $("unassigned-households-panel");
  const sidebar = document.querySelector(".sidebar");
  const ministerExpanded = Boolean(state.bucketPanels.minister);
  const householdExpanded = Boolean(state.bucketPanels.household);
  const hasExpandedPanel = ministerExpanded || householdExpanded;
  sidebar.classList.toggle("is-minister-expanded", ministerExpanded && !householdExpanded);
  sidebar.classList.toggle("is-household-expanded", householdExpanded && !ministerExpanded);
  sidebar.classList.toggle("is-both-expanded", ministerExpanded && householdExpanded);
  ministerPanel.classList.toggle("is-expanded", ministerExpanded);
  ministerPanel.classList.toggle("is-collapsed", hasExpandedPanel && !ministerExpanded);
  householdPanel.classList.toggle("is-expanded", householdExpanded);
  householdPanel.classList.toggle("is-collapsed", hasExpandedPanel && !householdExpanded);
  document.querySelectorAll("[data-panel-expand]").forEach((button) => {
    const expanded = Boolean(state.bucketPanels[button.dataset.panelExpand]);
    button.setAttribute("aria-expanded", String(expanded));
    button.title = expanded ? `Collapse ${button.dataset.panelExpand === "minister" ? "ministers" : "households"}` : `Expand ${button.dataset.panelExpand === "minister" ? "ministers" : "households"}`;
    button.textContent = expanded ? "⤡" : "⤢";
  });
  const ministers = state.unassignedMinisters.filter((person) => (ministerView === "ready" ? person.ready : !person.ready) && (!ministerQuery || [person.name, person.address, person.email].some((value) => matches(value, ministerQuery))));
  const households = state.unassignedHouseholds.filter((household) => (householdView === "ready" ? household.ready : !household.ready) && (householdAssign === "all" || householdAssign === (household.assign || "none")) && (!householdQuery || [household.name, household.address, ...(household.members || []).map((member) => member.name)].some((value) => matches(value, householdQuery))));
  els.unassignedMinisters.innerHTML = ministers.length ? ministers.map((person) => personHtml(person, "minister", { bucket: true })).join("") : `<div class="bucket-empty">${ministerView === "ready" ? "No ministers are ready yet." : "No ministers are waiting for review."}</div>`;
  els.unassignedHouseholds.innerHTML = households.length ? households.map((household) => personHtml(household, "household", { bucket: true })).join("") : `<div class="bucket-empty">${householdView === "ready" ? "No households are ready yet." : "No households are waiting for review."}</div>`;
  document.querySelectorAll("[data-bucket-tab]").forEach((button) => {
    const isActive = state.bucketViews[button.dataset.bucketTab] === button.dataset.bucketView;
    button.classList.toggle("is-active", isActive);
    button.setAttribute("aria-selected", String(isActive));
    button.onclick = () => { state.bucketViews[button.dataset.bucketTab] = button.dataset.bucketView; renderBuckets(); };
  });
  document.querySelectorAll("#unassigned-ministers [data-action], #unassigned-households [data-action]").forEach((button) => {
    if (button.dataset.actionBound === "true") return;
    button.dataset.actionBound = "true";
    button.addEventListener(button.dataset.action === "set-assign" ? "change" : "click", handleAction);
  });
  bindPersonDragEvents();
  for (const zone of [els.unassignedMinisters, els.unassignedHouseholds]) bindDropZone(zone, zone.dataset.dropKind);
  bindBucketPanel($("unassigned-ministers-panel"), "minister");
  bindBucketPanel($("unassigned-households-panel"), "household");
  els.householdAssignFilter.value = householdAssign;
}

function renderDiagram() {
  const districtMatches = (district) => state.filters.district === "all" || clean(district.id) === clean(state.filters.district);
  const districts = state.districts.filter((district) => districtMatches(district) && district.routes.some((route) => visibleRoute(route, district)));
  const districtDropbar = `<div class="route-district-dropbar" aria-label="Move route to district">${state.districts.map((district) => `<div class="district-drop-target" data-district-drop="${esc(district.id)}" role="button" tabindex="0">Drop in ${esc(district.name)}</div>`).join("")}</div>`;
  els.diagram.innerHTML = districtDropbar + districts.map((district) => {
    const routes = district.routes.filter((route) => visibleRoute(route, district));
    return `<section class="district-column" data-district-id="${esc(district.id)}">
      <div class="district-header"><div class="district-title"><h3>${esc(district.name)}</h3><span>${district.routes.length} routes</span></div><div class="district-header-actions"><span class="district-drop-hint">Drop route here</span><button class="button button-quiet add-route-button" type="button" data-action="add-route" data-district-id="${esc(district.id)}">+ Route</button></div></div>
      <div class="route-stack" data-district-drop="${esc(district.id)}">${routes.length ? routes.map((route) => routeHtml(route)).join("") : `<div class="empty-route">No routes match the current filters.</div>`}</div>
    </section>`;
  }).join("");
  if (!districts.length && state.districts.length) els.diagram.innerHTML = `<div class="empty-state"><div class="empty-orb">⌕</div><h2>No routes match those filters</h2><p>Try clearing the search or widening the district and household filters.</p></div>`;
  bindDiagramEvents();
}

function routeHtml(route) {
  const sortedHouseholds = [...route.households].sort((a, b) => state.filters.sort === "needs" ? Number(b.highNeeds) - Number(a.highNeeds) || normalize(a.name).localeCompare(normalize(b.name)) : normalize(a.name).localeCompare(normalize(b.name)));
  const locked = route.locked;
  const householdSection = state.filters.collapseHouseholds ? "" : `<div class="route-section-label"><span>Households</span><span>${route.households.length} assigned</span></div><div class="household-column-head"><span></span><span>Household</span><span>assign</span><span></span></div><div class="route-drop" data-route-drop="${esc(route.id)}" data-route-id="${esc(route.id)}" data-drop-kind="household">${sortedHouseholds.map((household) => personHtml(household, "household", { route: true, showMove: true })).join("")}</div>`;
  return `<article class="route-card ${locked ? "is-locked" : ""}" draggable="${locked ? "false" : "true"}" data-route-id="${esc(route.id)}">
    <div class="route-head"><div class="route-label"><span class="route-grip">⋮⋮</span><div><div class="route-name">${esc(route.name)}</div><div class="route-sub">${route.ministers.length} ministers · ${route.households.length} households</div></div></div><div class="route-actions"><button class="button-icon route-notes-button ${route.notes ? "has-notes" : ""}" title="${route.notes ? "Edit route notes" : "Add route notes"}" aria-label="${route.notes ? "Edit route notes" : "Add route notes"}" data-action="route-notes" data-route-id="${esc(route.id)}">📝</button><button class="button-icon" title="View route map" data-action="route-map" data-route-id="${esc(route.id)}">🗺️</button><button class="button-icon lock-button ${locked ? "is-locked" : ""}" title="${locked ? "Unlock route" : "Lock route"}" data-action="toggle-lock" data-route-id="${esc(route.id)}"><span class="lock-glyph" aria-hidden="true"></span></button><button class="button-icon" title="Dissolve route" data-action="dissolve" data-route-id="${esc(route.id)}">⊗</button></div></div>
    ${route.notes ? `<div class="route-note-preview" title="${esc(route.notes)}"><span aria-hidden="true">📝</span>${esc(route.notes)}</div>` : ""}
    <div class="route-body"><div class="route-section-label"><span>Ministers</span><span>${locked ? "locked" : "drag to move"}</span></div><div class="route-drop" data-route-drop="${esc(route.id)}" data-route-id="${esc(route.id)}" data-drop-kind="minister">${route.ministers.map((person) => personHtml(person, "minister", { route: true, showMove: true })).join("")}</div>${householdSection}</div>
  </article>`;
}

function bindDiagramEvents() {
  document.querySelectorAll(".diagram [data-action]").forEach((button) => button.addEventListener(button.dataset.action === "set-assign" ? "change" : "click", handleAction));
  bindPersonDragEvents();
  document.querySelectorAll(".route-card[data-route-id]").forEach((element) => {
    element.addEventListener("dragstart", (event) => {
      if (event.target.closest("[data-drag-kind], button")) return;
      activeDrag = { kind: "route", id: element.dataset.routeId };
      event.dataTransfer.effectAllowed = "move";
      event.dataTransfer.setData("text/plain", JSON.stringify(activeDrag));
      element.classList.add("is-dragging");
      els.diagram.classList.add("is-route-dragging");
    });
    element.addEventListener("dragend", () => {
      activeDrag = null;
      element.classList.remove("is-dragging");
      els.diagram.classList.remove("is-route-dragging");
      document.querySelectorAll(".district-drop-target, .district-column").forEach((target) => target.classList.remove("is-dragover"));
    });
  });
  document.querySelectorAll("[data-route-drop]").forEach((zone) => bindDropZone(zone, zone.dataset.dropKind));
  document.querySelectorAll("[data-district-drop]").forEach((zone) => {
    const visualTarget = zone.classList.contains("district-drop-target") ? zone : zone.closest(".district-column");
    const acceptRouteDrag = (event) => {
      const data = parseDrag(event);
      if (data.kind !== "route") return;
      event.preventDefault();
      event.dataTransfer.dropEffect = "move";
      visualTarget?.classList.add("is-dragover");
    };
    zone.addEventListener("dragenter", acceptRouteDrag);
    zone.addEventListener("dragover", acceptRouteDrag);
    zone.addEventListener("dragleave", () => visualTarget?.classList.remove("is-dragover"));
    zone.addEventListener("drop", (event) => {
      const data = parseDrag(event);
      if (data.kind !== "route") return;
      event.preventDefault();
      visualTarget?.classList.remove("is-dragover");
      moveDroppedItem(data, zone.dataset.districtDrop);
    });
  });
}

function bindPersonDragEvents() {
  document.querySelectorAll("[data-drag-kind]").forEach((element) => {
    if (element.dataset.dragBound === "true") return;
    element.dataset.dragBound = "true";
    element.addEventListener("dragstart", handleDragStart);
    element.addEventListener("dragend", handlePersonDragEnd);
  });
}

function bindDropZone(zone, acceptedKind) {
  if (zone.dataset.dropBound === "true") return;
  zone.dataset.dropBound = "true";
  const getDropTarget = () => zone.dataset.routeId || zone.dataset.routeDrop || zone.closest("[data-route-id]")?.dataset.routeId || "unassigned";
  zone.addEventListener("dragover", (event) => { const data = parseDrag(event); if (data.kind === acceptedKind) { event.preventDefault(); zone.classList.add("is-dragover"); } });
  zone.addEventListener("dragleave", () => zone.classList.remove("is-dragover"));
  zone.addEventListener("drop", (event) => {
    event.preventDefault();
    zone.classList.remove("is-dragover");
    const data = parseDrag(event);
    const dropTarget = getDropTarget();
    console.info("[dragdrop] drop", JSON.stringify({
      acceptedKind,
      data,
      dropTarget,
      zoneRouteId: zone.dataset.routeId || "",
      zoneRouteDrop: zone.dataset.routeDrop || "",
      cardRouteId: zone.closest(".route-card")?.dataset.routeId || "",
    }, null, 2));
    if (data.kind === acceptedKind) moveDroppedItem(data, dropTarget, dropTarget === "unassigned" ? true : null);
  });
}

function bindBucketPanel(panel, acceptedKind) {
  if (!panel || panel.dataset.dropBound === "true") return;
  panel.dataset.dropBound = "true";
  panel.addEventListener("dragover", (event) => {
    if (event.target.closest(".bucket-dropzone")) return;
    const data = parseDrag(event);
    if (data.kind === acceptedKind) { event.preventDefault(); panel.classList.add("is-dragover"); }
  });
  panel.addEventListener("dragleave", (event) => { if (!panel.contains(event.relatedTarget)) panel.classList.remove("is-dragover"); });
  panel.addEventListener("drop", (event) => {
    if (event.target.closest(".bucket-dropzone")) return;
    event.preventDefault();
    panel.classList.remove("is-dragover");
    const data = parseDrag(event);
    if (data.kind === acceptedKind) moveDroppedItem(data, "unassigned", true);
  });
}

function parseDrag(event) {
  try {
    const parsed = JSON.parse(event.dataTransfer.getData("text/plain"));
    if (parsed?.kind && parsed?.id) return parsed;
  } catch {}
  return activeDrag || {};
}
function handleDragStart(event) {
  const element = event.currentTarget;
  activeDrag = { kind: element.dataset.dragKind, id: element.dataset.dragId };
  event.dataTransfer.effectAllowed = "move";
  event.dataTransfer.setData("text/plain", JSON.stringify(activeDrag));
  els.diagram.classList.add("is-person-dragging", `is-${activeDrag.kind}-dragging`);
}

function handlePersonDragEnd() {
  if (activeDrag?.kind === "route") return;
  activeDrag = null;
  els.diagram.classList.remove("is-person-dragging", "is-minister-dragging", "is-household-dragging");
  document.querySelectorAll(".route-drop.is-dragover, .bucket-dropzone.is-dragover, .bucket-panel.is-dragover").forEach((target) => target.classList.remove("is-dragover"));
}

function removeItemFromRoute(kind, id) {
  const key = kind === "minister" ? "ministers" : "households";
  const route = routeForItem(kind, id);
  if (!route) return null;
  const index = route[key].findIndex((item) => item.id === id);
  if (index < 0) return null;
  return { route, item: route[key].splice(index, 1)[0] };
}

function moveDroppedItem(data, target, targetReady = null) {
  if (!data.id || !data.kind) return;
  if (data.kind === "route") {
    activeDrag = null;
    els.diagram.classList.remove("is-route-dragging");
    const sourceDistrict = state.districts.find((district) => district.routes.some((route) => route.id === data.id));
    const destination = findDistrict(target);
    if (!sourceDistrict || !destination || sourceDistrict.id === destination.id) return;
    const index = sourceDistrict.routes.findIndex((route) => route.id === data.id);
    const [route] = sourceDistrict.routes.splice(index, 1);
    destination.routes.push(route);
    markDirty();
    toast(`${route.name} moved to ${destination.name}.`);
    render();
    return;
  }
  const destinationRoute = target === "unassigned" ? null : findRoute(target);
  console.debug("[dragdrop] destination lookup", JSON.stringify({
    data,
    target,
    destinationRoute: destinationRoute ? { id: destinationRoute.id, name: destinationRoute.name } : null,
    routes: allRoutes().map((route) => ({ id: route.id, name: route.name })),
  }, null, 2));
  if (target !== "unassigned" && !destinationRoute) {
    console.error("[dragdrop] destination route not found", JSON.stringify({
      target,
      data,
      routes: allRoutes().map((route) => ({ id: route.id, name: route.name })),
    }, null, 2));
    toast("That route is no longer available. Refresh the board and try again.", "error");
    return;
  }
  if (destinationRoute?.locked) { toast("That route is locked. Unlock it before moving people.", "error"); return; }
  const key = data.kind === "minister" ? "ministers" : "households";
  let item;
  const sourceRoute = routeForItem(data.kind, data.id);
  if (sourceRoute?.locked) { toast("That route is locked. Unlock it before moving people.", "error"); return; }
  if (sourceRoute) {
    const index = sourceRoute[key].findIndex((candidate) => candidate.id === data.id);
    item = sourceRoute[key].splice(index, 1)[0];
  } else {
    const bucket = data.kind === "minister" ? state.unassignedMinisters : state.unassignedHouseholds;
    const index = bucket.findIndex((candidate) => candidate.id === data.id);
    if (index < 0) return;
    item = bucket.splice(index, 1)[0];
    if (target !== "unassigned" && !item.ready) { bucket.splice(index, 0, item); toast("Mark this person ready before placing them on a route.", "error"); return; }
  }
  if (target === "unassigned") {
    if (targetReady !== null) item.ready = targetReady;
    item.keepUnassigned = true;
    (data.kind === "minister" ? state.unassignedMinisters : state.unassignedHouseholds).push(item);
  } else {
    item.keepUnassigned = false;
    destinationRoute[key].push(item);
  }
  if (data.kind === "minister") {
    refreshRouteName(sourceRoute);
    refreshRouteName(destinationRoute);
  }
  markDirty();
  toast(target === "unassigned" ? `${item.name} moved to ${item.ready ? "ready" : "not ready"}.` : `${item.name} added to ${destinationRoute.name}.`);
  render();
}

function handleAction(event) {
  event.stopPropagation();
  const action = event.currentTarget.dataset.action;
  if (action === "add-route") {
    const district = findDistrict(event.currentTarget.dataset.districtId);
    if (!district) return;
    district.routes.unshift({ id: uid("route"), name: "Open route", notes: "", locked: false, ministers: [], households: [], source: "manual" });
    state.filters.search = "";
    els.search.value = "";
    markDirty();
    toast(`${district.name} route created.`);
    render();
    return;
  }
  if (action === "move-unassigned") moveDroppedItem({ kind: event.currentTarget.dataset.kind, id: event.currentTarget.dataset.id }, "unassigned");
  if (action === "set-assign") {
    const household = allAssignedHouseholds().find((item) => item.id === event.currentTarget.dataset.id) || state.unassignedHouseholds.find((item) => item.id === event.currentTarget.dataset.id);
    if (household) { household.assign = event.currentTarget.value; if (state.unassignedHouseholds.includes(household)) household.keepUnassigned = true; markDirty(); render(); }
  }
  if (action === "toggle-needs") {
    const household = allAssignedHouseholds().find((item) => item.id === event.currentTarget.dataset.id) || state.unassignedHouseholds.find((item) => item.id === event.currentTarget.dataset.id);
    if (household) { household.highNeeds = !household.highNeeds; if (state.unassignedHouseholds.includes(household)) household.keepUnassigned = true; markDirty(); render(); }
  }
  if (action === "toggle-ready") {
    const bucket = event.currentTarget.dataset.kind === "minister" ? state.unassignedMinisters : state.unassignedHouseholds;
    const item = bucket.find((candidate) => candidate.id === event.currentTarget.dataset.id);
    if (item) { item.ready = !item.ready; item.keepUnassigned = true; markDirty(); toast(item.ready ? `${item.name} marked ready for assignment.` : `${item.name} moved back to not ready.`); render(); }
  }
  if (action === "toggle-keep-unassigned") {
    const bucket = event.currentTarget.dataset.kind === "minister" ? state.unassignedMinisters : state.unassignedHouseholds;
    const item = bucket.find((candidate) => candidate.id === event.currentTarget.dataset.id);
    if (item) { item.keepUnassigned = !item.keepUnassigned; markDirty(); toast(item.keepUnassigned ? `${item.name} will be kept through refreshed lists.` : `${item.name} can be removed when absent from a refreshed list.`); render(); }
  }
  if (action === "toggle-lock") {
    const route = findRoute(event.currentTarget.dataset.routeId);
    if (route) { route.locked = !route.locked; markDirty(); toast(route.locked ? `${route.name} locked.` : `${route.name} unlocked.`); render(); }
  }
  if (action === "dissolve") openDissolve(findRoute(event.currentTarget.dataset.routeId));
  if (action === "route-notes") openRouteNotes(findRoute(event.currentTarget.dataset.routeId));
  if (action === "route-map") openRouteMap(findRoute(event.currentTarget.dataset.routeId));
}

function openDissolve(route) {
  if (!route) return;
  if (route.locked) { toast("That route is locked. Unlock it before dissolving it.", "error"); return; }
  els.modalConfirm.classList.remove("button-primary");
  els.modalConfirm.classList.add("button-danger");
  els.modalTitle.textContent = "Dissolve route?";
  els.modalCopy.textContent = `This will move ${route.ministers.length} minister${route.ministers.length === 1 ? "" : "s"} and ${route.households.length} household${route.households.length === 1 ? "" : "s"} into the ready-to-assign buckets.`;
  els.modalBackdrop.classList.remove("hidden");
  els.modalConfirm.textContent = "Dissolve route";
  const confirm = () => { route.ministers.forEach((item) => { item.ready = true; item.keepUnassigned = true; }); route.households.forEach((item) => { item.ready = true; item.keepUnassigned = true; }); state.unassignedMinisters.push(...route.ministers); state.unassignedHouseholds.push(...route.households); const district = routeDistrict(route.id); district.routes = district.routes.filter((candidate) => candidate.id !== route.id); markDirty(); closeModal(); toast(`${route.name} dissolved.`); render(); };
  els.modalConfirm.onclick = confirm;
}
function openClearWorkspace() {
  els.modalConfirm.classList.remove("button-primary");
  els.modalConfirm.classList.add("button-danger");
  els.modalTitle.textContent = "Clear workspace?";
  els.modalCopy.textContent = "This will remove the loaded assignments, unassigned lists, and any unsaved changes from the workspace.";
  els.modalConfirm.textContent = "Clear workspace";
  els.modalBackdrop.classList.remove("hidden");
  els.modalConfirm.onclick = () => { resetWorkspace(); closeModal(); };
}
function openRouteNotes(route) {
  if (!route) return;
  els.modalTitle.textContent = `${route.name} notes`;
  els.modalCopy.textContent = "Add a note for this route. It will be saved with the workspace and included in exports.";
  els.modalEditor.value = route.notes || "";
  els.modalEditor.classList.remove("hidden");
  els.modalBackdrop.classList.remove("hidden");
  els.modalConfirm.classList.remove("button-danger");
  els.modalConfirm.classList.add("button-primary");
  els.modalConfirm.textContent = "Save notes";
  els.modalConfirm.onclick = () => {
    route.notes = els.modalEditor.value.trim();
    markDirty();
    closeModal();
    toast(route.notes ? "Route notes saved." : "Route notes cleared.");
    render();
  };
  requestAnimationFrame(() => els.modalEditor.focus());
}
function closeModal() { els.modalBackdrop.classList.add("hidden"); els.modalConfirm.onclick = null; els.modalConfirm.classList.remove("button-primary"); els.modalConfirm.classList.add("button-danger"); els.modalTitle.textContent = "Dissolve route?"; els.modalCopy.textContent = ""; els.modalEditor.value = ""; els.modalEditor.classList.add("hidden"); els.modalConfirm.textContent = "Dissolve route"; }

async function togglePanelFullscreen(panelId) {
  const panel = $(panelId);
  if (!panel || !document.fullscreenEnabled) {
    toast("Full screen is not available in this browser.", "error");
    return;
  }
  try {
    if (document.fullscreenElement === panel) await document.exitFullscreen();
    else {
      if (document.fullscreenElement) await document.exitFullscreen();
      await panel.requestFullscreen();
    }
  } catch (error) {
    toast(error.message || "Could not enter full screen.", "error");
  }
}

function updatePanelFullscreenButtons() {
  document.querySelectorAll(".bucket-panel").forEach((panel) => panel.classList.toggle("is-panel-fullscreen", document.fullscreenElement === panel));
  document.querySelectorAll("[data-panel-fullscreen]").forEach((button) => {
    const active = document.fullscreenElement?.id === button.dataset.panelFullscreen;
    button.textContent = active ? "×" : "⛶";
    button.title = active ? "Exit full screen" : `Full screen ${button.dataset.panelFullscreen.includes("households") ? "households" : "ministers"}`;
    button.setAttribute("aria-label", button.title);
  });
}

function closeMap() {
  els.mapBackdrop.classList.add("hidden");
  if (els.routeMap._leafletMap) {
    els.routeMap._leafletMap.remove();
    els.routeMap._leafletMap = null;
  }
}

async function geocodeRoute(route) {
  const addressItems = [
    ...route.ministers.map((person) => ({ kind: "minister", item: person })),
    ...route.households.map((household) => ({ kind: "household", item: household })),
  ].filter((entry) => entry.item.address);
  const addresses = [...new Set(addressItems.map((entry) => entry.item.address))];
  if (!addresses.length) return { total: 0, located: 0 };
  const response = await fetch("/api/geocode", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ addresses }) });
  const payload = await response.json();
  if (!response.ok) throw new Error(payload.error || "Geocoding failed.");
  const byAddress = new Map((payload.results || []).map((result) => [result.key || geocodeKeyClient(result.address), result]));
  for (const entry of addressItems) {
    const result = byAddress.get(geocodeKeyClient(entry.item.address));
    if (result) {
      entry.item.lat = result.lat;
      entry.item.lon = result.lon;
      entry.item.geocodeSource = result.source;
    }
  }
  return { total: addressItems.length, located: addressItems.filter((entry) => Number.isFinite(entry.item.lat) && Number.isFinite(entry.item.lon)).length, cached: payload.cached || 0, geocoded: payload.geocoded || 0 };
}

function geocodeKeyClient(address) {
  return clean(address).replace(/,?\s*(Apt\.?|Unit|Ste\.?|Suite|Trlr|Trailer|Rm\.?|#)\s*\S+/ig, "").replace(/(\d{5})-\d{4}\b/g, "$1").replace(/,/g, " ").replace(/\s+/g, " ").trim().toLowerCase();
}

function popupHtml(kind, item) {
  const label = kind === "minister" ? "Minister" : (item.highNeeds ? "High needs household" : "Household");
  return `<div class="popup-kicker">${esc(label)}</div><div class="popup-name">${esc(item.name)}</div><div class="popup-address">${esc(item.address || "Address unavailable")}</div>`;
}

function renderRouteMap(route) {
  if (!window.L) throw new Error("Map library did not load.");
  if (els.routeMap._leafletMap) els.routeMap._leafletMap.remove();
  const map = window.L.map(els.routeMap, { zoomControl: true, attributionControl: true });
  els.routeMap._leafletMap = map;
  window.L.tileLayer("https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png", { maxZoom: 19, attribution: "&copy; OpenStreetMap contributors" }).addTo(map);
  const points = [];
  for (const minister of route.ministers) {
    if (!Number.isFinite(minister.lat) || !Number.isFinite(minister.lon)) continue;
    const point = [minister.lat, minister.lon]; points.push(point);
    window.L.circleMarker(point, { radius: 9, color: "#1d5148", weight: 3, fillColor: "#2c7465", fillOpacity: .9 }).addTo(map).bindPopup(popupHtml("minister", minister));
  }
  for (const household of route.households) {
    if (!Number.isFinite(household.lat) || !Number.isFinite(household.lon)) continue;
    const point = [household.lat, household.lon]; points.push(point);
    window.L.circleMarker(point, { radius: 8, color: "#a65b20", weight: 2, fillColor: household.highNeeds ? "#d15f31" : "#d58b42", fillOpacity: .92 }).addTo(map).bindPopup(popupHtml("household", household));
  }
  if (points.length === 1) map.setView(points[0], 15);
  else if (points.length > 1) map.fitBounds(points, { padding: [35, 35] });
  else map.setView([47.38, -122.2], 11);
  setTimeout(() => map.invalidateSize(), 80);
}

async function openRouteMap(route) {
  if (!route) return;
  els.mapTitle.textContent = `${route.name} · ${routeDistrict(route.id)?.name || "District"}`;
  els.mapStatus.textContent = "Checking the shared address cache...";
  els.mapCounts.textContent = "";
  els.mapBackdrop.classList.remove("hidden");
  try {
    const summary = await geocodeRoute(route);
    renderRouteMap(route);
    els.mapStatus.textContent = summary.total ? `${summary.located} of ${summary.total} addresses located. Cached results are reused automatically.` : "No addresses were available for this route.";
    els.mapCounts.textContent = `${route.ministers.length} ministers · ${route.households.length} households`;
  } catch (error) {
    els.mapStatus.textContent = error.message || "Could not build the route map.";
    els.mapCounts.textContent = "";
    toast(error.message || "Could not build the route map.", "error");
  }
}

function parsePhone(value) { return /(?:\+?1[\s.-]?)?(?:\(?\d{3}\)?[\s.-]?\d{3}[\s.-]?\d{4})/.test(clean(value)); }
function parseAddress(lines) { return lines.filter((line) => !/@/.test(line) && !parsePhone(line)).join(", "); }
function ministerLastName(value) {
  const name = clean(value);
  if (!name) return "";
  return name.includes(",") ? clean(name.split(",")[0]) : name.split(/\s+/).pop();
}
function routeNameFromMinisters(ministers, fallback = "Open route") {
  const names = (ministers || []).map((minister) => ministerLastName(minister.name)).filter(Boolean);
  return names.length ? names.join(" & ") : fallback;
}
function refreshRouteName(route) {
  if (route) route.name = routeNameFromMinisters(route.ministers, route.name || "Open route");
}
function likelyCardName(value) {
  const text = clean(value);
  return Boolean(text) && !parsePhone(text) && !/@/.test(text) && !/\d/.test(text) && !/^(?:apt\.?|unit|#)\b/i.test(text);
}
function groupCards(lines, minX, maxX) {
  const selected = lines.filter((line) => line.x >= minX && line.x < maxX).sort((a, b) => a.y - b.y);
  const groups = [];
  for (const line of selected) {
    const last = groups[groups.length - 1];
    const likelyName = likelyCardName(line.text);
    const lastText = last?.[last.length - 1]?.text || "";
    if (!last || /@/.test(lastText) || (likelyName && last.length >= 2)) groups.push([line]); else last.push(line);
  }
  return groups;
}
function parseMinisterCard(group) {
  const lines = group.map((line) => line.text).filter(Boolean);
  const email = lines.find((line) => /@/.test(line)) || "";
  const phone = lines.find(parsePhone) || "";
  return { id: uid("minister"), name: lines[0] || "Unnamed minister", phone, email, address: parseAddress(lines.slice(1)), ready: true, source: "pdf" };
}
function parseHouseholdCard(group) {
  const lines = group.map((line) => line.text).filter(Boolean);
  const email = lines.find((line) => /@/.test(line)) || "";
  const phone = lines.find(parsePhone) || "";
  return { id: uid("household"), name: lines[0] || "Unnamed household", phone, email, address: parseAddress(lines.slice(1)), members: [], assign: "", highNeeds: false, ready: true, source: "pdf" };
}
function parseMemberLines(lines, householdCards) {
  const members = [];
  const selected = lines.filter((line) => line.x >= 285).sort((a, b) => a.y - b.y);
  for (let index = 0; index < selected.length;) {
    const current = selected[index];
    const combined = clean(current.text).match(/^(.+?)\s+(Male|Female)\s+(\d{1,2}\s+[A-Za-z]+)$/i);
    const name = memberDisplayName(combined ? combined[1] : current.text);
    if (!name || /^(Male|Female)$/i.test(name) || /^\d{1,2} \w+$/i.test(name)) { index += 1; continue; }
    const gender = combined ? combined[2] : selected[index + 1]?.text || "";
    const birthday = combined ? combined[3] : selected[index + 2]?.text || "";
    const member = { name, gender, birthday };
    let household = householdCards.slice().reverse().find((card) => card._top <= current.y + 4);
    if (!household) household = householdCards[0];
    household?.members.push(member);
    members.push(member);
    index += combined ? 1 : 3;
  }
  return members;
}

async function extractPageLines(page) {
  const content = await page.getTextContent();
  const height = page.view[3] || page.getViewport({ scale: 1 }).height;
  const raw = content.items.map((item) => {
    const x = item.transform[4];
    return { text: clean(item.str), x, y: height - item.transform[5], column: x < 140 ? 0 : x < 285 ? 1 : 2 };
  }).filter((item) => item.text);
  const lineGroups = [];
  for (const item of raw.sort((a, b) => a.y - b.y || a.x - b.x)) {
    const line = lineGroups.find((candidate) => candidate.column === item.column && Math.abs(candidate.y - item.y) < 2.5);
    if (line) { line.parts.push(item); line.x = Math.min(line.x, item.x); }
    else lineGroups.push({ y: item.y, x: item.x, column: item.column, parts: [item] });
  }
  return lineGroups.map((line) => ({ y: line.y, x: line.x, text: line.parts.sort((a, b) => a.x - b.x).map((part) => part.text).join(" ") }));
}

async function parsePdf(file) {
  const bytes = new Uint8Array(await file.arrayBuffer());
  const document = await pdfjsLib.getDocument({ data: bytes }).promise;
  const pages = [];
  for (let pageNumber = 1; pageNumber <= document.numPages; pageNumber += 1) pages.push(await extractPageLines(await document.getPage(pageNumber)));
  let currentDistrict = "District 1";
  const parsedDistricts = new Map();
  for (const lines of pages) {
    const districtHeader = lines.find((line) => /^District \d+$/i.test(line.text));
    if (districtHeader) currentDistrict = districtHeader.text;
    if (!parsedDistricts.has(currentDistrict)) parsedDistricts.set(currentDistrict, []);
    const district = parsedDistricts.get(currentDistrict);
    const separators = lines.filter((line) => /^\.+$/.test(line.text.replace(/\s+/g, "")) && line.x < 60).map((line) => line.y);
    const boundaries = [55, ...separators, 735].sort((a, b) => a - b);
    for (let index = 0; index < boundaries.length - 1; index += 1) {
      const start = boundaries[index]; const end = boundaries[index + 1];
      const segment = lines.filter((line) => line.y > start + 8 && line.y < end - 7 && !/^\.+$/.test(line.text.replace(/\s+/g, "")) && !/^(Ministering Assignments|Pine Tree Ward|Kent Washington Stake|\d+ Nov \d{4}|For Church Use Only|District \d+|Presidency Member:)/i.test(line.text) && !/^\+?[\d\s().-]+\s*\|\s*\S+@/i.test(line.text));
      const ministerGroups = groupCards(segment, 0, 140);
      const householdGroups = groupCards(segment, 140, 285);
      if (!ministerGroups.length || !householdGroups.length) continue;
      const ministers = ministerGroups.map(parseMinisterCard);
      const households = householdGroups.map((group) => { const household = parseHouseholdCard(group); household._top = group[0].y; return household; });
      parseMemberLines(segment, households);
      households.forEach((household) => delete household._top);
      district.push({ id: uid("route"), name: routeNameFromMinisters(ministers), notes: "", locked: false, ministers, households, sourcePage: pages.indexOf(lines) + 1 });
    }
  }
  return [...parsedDistricts.entries()].map(([name, routes]) => ({ id: uid("district"), name, routes }));
}

function rowValue(row, names) { const key = Object.keys(row).find((candidate) => names.includes(normalize(candidate))); return key ? row[key] : ""; }
function parseWorkbook(file) {
  return file.arrayBuffer().then((buffer) => {
    const workbook = spreadsheetLib.read(buffer, { type: "array" });
    const progressSheet = workbook.Sheets[workbook.SheetNames.find((name) => normalize(name) === "progress") || ""];
    if (progressSheet) {
      const progressRows = spreadsheetLib.utils.sheet_to_json(progressSheet, { header: 1, defval: "" });
      const serialized = progressRows.slice(1).map((row) => row[0] || "").join("") || progressRows[0]?.[0] || "";
      try {
        const savedState = JSON.parse(serialized);
        if (savedState && Array.isArray(savedState.districts) && Array.isArray(savedState.unassignedMinisters) && Array.isArray(savedState.unassignedHouseholds)) {
          return { savedState, sheetNames: workbook.SheetNames, hasMinisterSheet: workbook.SheetNames.some((name) => normalize(name).includes("minister")), hasHouseholdSheet: workbook.SheetNames.some((name) => normalize(name).includes("household")) };
        }
      } catch (error) {
        console.warn("Saved Progress sheet could not be read; importing the unassigned tabs instead.", error);
      }
    }
    const sheetName = (names) => workbook.SheetNames.find((name) => names.some((part) => normalize(name).includes(part)));
    const ministersSheet = sheetName(["unassigned ministers", "minister"]);
    const householdsSheet = sheetName(["unassigned households", "household"]);
    const assignmentsSheet = sheetName(["assignments"]);
    if (assignmentsSheet) {
      const assignmentRows = spreadsheetLib.utils.sheet_to_json(workbook.Sheets[assignmentsSheet], { defval: "" });
      const restored = restoreFromAssignmentsSheet(assignmentRows);
      if (restored) {
        restored.unassignedMinisters = ministersSheet ? spreadsheetLib.utils.sheet_to_json(workbook.Sheets[ministersSheet], { defval: "" }).map((row) => ({ id: uid("minister"), name: clean(rowValue(row, ["name", "minister"])), age: clean(rowValue(row, ["age"])), address: clean(rowValue(row, ["address"])), ready: parseReady(rowValue(row, ["ready", "is ready"])), keepUnassigned: parseReady(rowValue(row, ["keep", "keep unassigned"])), source: "saved-workbook" })).filter((item) => item.name) : [];
        restored.unassignedHouseholds = householdsSheet ? spreadsheetLib.utils.sheet_to_json(workbook.Sheets[householdsSheet], { defval: "" }).map((row) => ({ id: uid("household"), name: clean(rowValue(row, ["name", "household"])), address: clean(rowValue(row, ["address"])), members: [], assign: clean(rowValue(row, ["assign", "assignment"])), highNeeds: parseReady(rowValue(row, ["highneeds", "high needs"])), ready: parseReady(rowValue(row, ["ready", "is ready"])), keepUnassigned: parseReady(rowValue(row, ["keep", "keep unassigned"])), source: "saved-workbook" })).filter((item) => item.name) : [];
        return { savedState: restored, sheetNames: workbook.SheetNames, hasMinisterSheet: Boolean(ministersSheet), hasHouseholdSheet: Boolean(householdsSheet) };
      }
    }
    if (!ministersSheet && !householdsSheet) throw new Error("Workbook needs Unassigned Ministers and/or Unassigned Households tabs.");
    const ministers = ministersSheet ? spreadsheetLib.utils.sheet_to_json(workbook.Sheets[ministersSheet], { defval: "" }).map((row) => ({ id: uid("minister"), name: clean(rowValue(row, ["name", "minister"])), age: clean(rowValue(row, ["age"])), address: clean(rowValue(row, ["address"])), ready: parseReady(rowValue(row, ["ready", "is ready"])), keepUnassigned: parseReady(rowValue(row, ["keep", "keep unassigned"])), source: "workbook" })).filter((item) => item.name) : [];
    const households = householdsSheet ? spreadsheetLib.utils.sheet_to_json(workbook.Sheets[householdsSheet], { defval: "" }).map((row) => ({ id: uid("household"), name: clean(rowValue(row, ["name", "household"])), address: clean(rowValue(row, ["address"])), members: [], assign: clean(rowValue(row, ["assign", "assignment"])), highNeeds: parseReady(rowValue(row, ["highneeds", "high needs"])), ready: parseReady(rowValue(row, ["ready", "is ready"])), keepUnassigned: parseReady(rowValue(row, ["keep", "keep unassigned"])), source: "workbook" })).filter((item) => item.name) : [];
    return { ministers, households, sheetNames: workbook.SheetNames, hasMinisterSheet: Boolean(ministersSheet), hasHouseholdSheet: Boolean(householdsSheet) };
  });
}

function parseReady(value) {
  const normalized = normalize(value);
  return ["yes", "true", "1", "ready"].includes(normalized);
}

function restoreFromAssignmentsSheet(rows) {
  if (!Array.isArray(rows) || !rows.length || !Object.keys(rows[0]).some((key) => normalize(key) === "district")) return null;
  const districts = [];
  const districtMap = new Map();
  const routeMap = new Map();
  for (const row of rows) {
    const districtName = clean(rowValue(row, ["district"])) || "Unassigned district";
    const routeName = clean(rowValue(row, ["route"])) || "Imported route";
    if (!districtMap.has(districtName)) {
      const district = { id: uid("district"), name: districtName, routes: [] };
      districtMap.set(districtName, district);
      districts.push(district);
    }
    const district = districtMap.get(districtName);
    const routeId = clean(rowValue(row, ["routeid", "route id"]));
    const routeKey = routeId || `${districtName}::${routeName}`;
    if (!routeMap.has(routeKey)) {
      const route = { id: routeId || uid("route"), name: routeName, notes: clean(rowValue(row, ["notes", "route notes"])), locked: parseReady(rowValue(row, ["locked"])), ministers: [], households: [] };
      routeMap.set(routeKey, route);
      district.routes.push(route);
    }
    const route = routeMap.get(routeKey);
    const ministerNames = clean(rowValue(row, ["ministers"])).split(/\s+&\s+/).map(clean).filter(Boolean);
    for (const name of ministerNames) {
      if (!route.ministers.some((minister) => normalize(minister.name) === normalize(name))) route.ministers.push({ id: uid("minister"), name, address: "", ready: true, source: "saved-workbook" });
    }
    const householdName = clean(rowValue(row, ["household"]));
    if (householdName) route.households.push({ id: uid("household"), name: householdName, address: clean(rowValue(row, ["address"])), assign: clean(rowValue(row, ["assign", "assignment"])), highNeeds: parseReady(rowValue(row, ["highneeds", "high needs"])), ready: true, members: clean(rowValue(row, ["householdmembers", "household members"])).split(" | ").map((name) => ({ name, gender: "", birthday: "" })).filter((member) => member.name), source: "saved-workbook" });
  }
  districts.forEach((district) => district.routes.forEach(refreshRouteName));
  return { version: 1, districts, unassignedMinisters: [], unassignedHouseholds: [], bucketViews: { minister: "not-ready", household: "not-ready" }, bucketPanels: { minister: false, household: false }, filters: { search: "", district: "all", households: [], householdsAny: true, sort: "name" } };
}

function restoreSavedState(savedState) {
  state.districts = savedState.districts || [];
  state.districts.forEach((district) => district.routes.forEach(refreshRouteName));
  state.unassignedMinisters = savedState.unassignedMinisters || [];
  state.unassignedHouseholds = savedState.unassignedHouseholds || [];
  state.bucketViews = { minister: "not-ready", household: "not-ready", ...(savedState.bucketViews || {}) };
  state.bucketPanels = { minister: false, household: false, ...(savedState.bucketPanels || {}) };
  state.bucketFilters = { householdAssign: "all", ...(savedState.bucketFilters || {}) };
  const savedFilters = savedState.filters || {};
  state.filters = { search: "", district: "all", households: [], householdsAny: true, sort: "name", collapseHouseholds: false, ...savedFilters };
  state.filters.households = householdFilterValues(state.filters.households);
  if (!("householdsAny" in savedFilters)) state.filters.householdsAny = !state.filters.households.length;
  state.baseline = savedState.baseline?.districts ? {
    sourceName: savedState.baseline.sourceName || "starting PDF",
    districts: snapshotDistricts(savedState.baseline.districts),
  } : null;
  els.search.value = state.filters.search;
  syncHouseholdFilterControl();
  els.householdSort.value = state.filters.sort;
  els.collapseHouseholds.checked = Boolean(state.filters.collapseHouseholds);
  els.householdAssignFilter.value = state.bucketFilters.householdAssign;
  state.pdfLoaded = state.districts.length > 0;
  state.isDirty = false;
  updateBaselineStatus();
  updateSaveStatus();
}

function reconcileBucket(items, existing, kind) {
  const existingByName = new Map(existing.map((item) => [normalize(item.name), item]));
  const matchedNames = new Set();
  const reconciled = items.filter((item) => clean(item.name)).map((item) => {
    const key = normalize(item.name);
    const previous = existingByName.get(key);
    if (!previous || matchedNames.has(key)) return item;
    matchedNames.add(key);
    const addressChanged = normalize(previous.address) !== normalize(item.address);
    return {
      ...previous,
      ...item,
      id: previous.id,
      ready: previous.ready,
      keepUnassigned: Boolean(previous.keepUnassigned || item.keepUnassigned),
      ...(kind === "household" ? {
        assign: previous.assign || "",
        highNeeds: Boolean(previous.highNeeds),
        members: item.members?.length ? item.members : (previous.members || []),
      } : {}),
      ...(addressChanged ? { lat: undefined, lon: undefined, geocodeSource: undefined } : { lat: previous.lat, lon: previous.lon, geocodeSource: previous.geocodeSource }),
    };
  });
  const protectedItems = existing.filter((item) => !matchedNames.has(normalize(item.name)) && item.keepUnassigned);
  const removed = existing.filter((item) => !matchedNames.has(normalize(item.name)) && !item.keepUnassigned).length;
  return { items: reconciled.concat(protectedItems), removed, protected: protectedItems.length };
}

function pdfItemKeys(item, kind) {
  const keys = [];
  const name = normalize(item.name);
  if (kind === "household") {
    const members = (item.members || []).map((member) => normalize(member.name)).filter(Boolean).sort();
    if (members.length) keys.push(`members:${members.join("|")}`);
    const headName = normalize(item.members?.[0]?.name || item.name);
    if (headName) keys.push(`head:${headName}`);
    if (item.address) keys.push(`address:${normalize(item.address)}`);
    if (item.address && name) keys.push(`address:${normalize(item.address)}|name:${name}`);
  }
  if (name) keys.push(`name:${name}`);
  return keys;
}

function buildPdfItemIndex() {
  const index = new Map();
  const add = (item, kind, owner) => pdfItemKeys(item, kind).forEach((key) => { if (!index.has(key)) index.set(key, { item, kind, owner }); });
  state.districts.forEach((district) => district.routes.forEach((route) => {
    route.ministers.forEach((item) => add(item, "minister", { type: "route", route }));
    route.households.forEach((item) => add(item, "household", { type: "route", route }));
  }));
  state.unassignedMinisters.forEach((item) => add(item, "minister", { type: "bucket", bucket: state.unassignedMinisters }));
  state.unassignedHouseholds.forEach((item) => add(item, "household", { type: "bucket", bucket: state.unassignedHouseholds }));
  return index;
}

function findPdfItem(index, item, kind, usedItemIds = new Set()) {
  for (const key of pdfItemKeys(item, kind)) {
    const match = index.get(key);
    if (match && match.kind === kind && !usedItemIds.has(match.item.id)) return match;
  }
  return null;
}

function refreshPdfItem(existing, incoming, kind) {
  const existingAddress = normalize(existing.address);
  const incomingAddress = normalize(incoming.address);
  const preserved = {
    id: existing.id,
    ready: existing.ready,
    keepUnassigned: existing.keepUnassigned,
    lat: existing.lat,
    lon: existing.lon,
    geocodeSource: existing.geocodeSource,
  };
  if (kind === "household") {
    preserved.assign = existing.assign || "";
    preserved.highNeeds = Boolean(existing.highNeeds);
  }
  Object.assign(existing, incoming, preserved);
  if (existingAddress !== incomingAddress) {
    existing.lat = undefined;
    existing.lon = undefined;
    existing.geocodeSource = undefined;
  }
  return existing;
}

function routeMinisterKeys(route) { return route.ministers.map((item) => normalize(item.name)).filter(Boolean); }
function routeHouseholdKeys(route) { return route.households.flatMap((item) => pdfItemKeys(item, "household")).filter((key) => key.startsWith("members:") || key.startsWith("address:")); }
function overlap(left, right) { const rightSet = new Set(right); return left.filter((item) => rightSet.has(item)).length; }

function findPdfRoute(existingRoutes, incomingRoute, usedRouteIds) {
  const incomingMinisters = routeMinisterKeys(incomingRoute);
  const incomingHouseholds = routeHouseholdKeys(incomingRoute);
  const incomingMinisterSet = new Set(incomingMinisters);
  let best = null;
  let bestScore = 0;
  existingRoutes.forEach(({ district, route }) => {
    const candidate = route;
    if (usedRouteIds.has(candidate.id)) return;
    let score = 0;
    const candidateMinisters = routeMinisterKeys(candidate);
    const sameMinisterSet = candidateMinisters.length === incomingMinisters.length && candidateMinisters.every((name) => incomingMinisterSet.has(name));
    if (sameMinisterSet && incomingMinisters.length) score += 1000;
    if (normalize(candidate.name) === normalize(incomingRoute.name) && normalize(incomingRoute.name) !== "open route") score += 500;
    const ministerOverlap = overlap(routeMinisterKeys(candidate), incomingMinisters);
    const householdOverlap = overlap(routeHouseholdKeys(candidate), incomingHouseholds);
    score += ministerOverlap * 25 + householdOverlap * 5;
    if (normalize(district.name) === normalize(incomingRoute.districtName)) score += 2;
    if (score > bestScore) { best = candidate; bestScore = score; }
  });
  return best;
}

function mergePdfIntoWorkspace(parsedDistricts) {
  const itemIndex = buildPdfItemIndex();
  const usedItemIds = new Set();
  const usedRouteIds = new Set();
  let preserved = 0;
  let addedItems = 0;
  let addedRoutes = 0;
  let movedToUnassigned = 0;
  const existingRouteEntries = state.districts.flatMap((district) => district.routes.map((route) => ({ district, route })));
  const districtsByName = new Map(state.districts.map((district) => [normalize(district.name), district]));

  const mergeIncomingItem = (item, kind) => {
    const match = findPdfItem(itemIndex, item, kind, usedItemIds);
    if (match) {
      refreshPdfItem(match.item, item, kind);
      preserved += 1;
      usedItemIds.add(match.item.id);
      return match.item;
    }
    addedItems += 1;
    return item;
  };

  const mergedDistricts = [];
  parsedDistricts.forEach((incomingDistrict) => {
    const districtKey = normalize(incomingDistrict.name);
    const existingDistrict = districtsByName.get(districtKey);
    const district = { id: existingDistrict?.id || incomingDistrict.id || uid("district"), name: incomingDistrict.name, routes: [] };
    if (existingDistrict) district.name = existingDistrict.name;
    incomingDistrict.routes.forEach((incomingRoute) => {
      const sourceRoute = { ...incomingRoute, districtName: incomingDistrict.name };
      const existingRoute = findPdfRoute(existingRouteEntries, sourceRoute, usedRouteIds);
      const route = {
        id: existingRoute?.id || incomingRoute.id || uid("route"),
        name: incomingRoute.name,
        notes: existingRoute?.notes || "",
        locked: existingRoute ? Boolean(existingRoute.locked) : false,
        sourcePage: incomingRoute.sourcePage,
        ministers: incomingRoute.ministers.map((item) => mergeIncomingItem(item, "minister")),
        households: incomingRoute.households.map((item) => mergeIncomingItem(item, "household")),
      };
      refreshRouteName(route);
      district.routes.push(route);
      usedRouteIds.add(route.id);
      if (!existingRoute) addedRoutes += 1;
    });
    mergedDistricts.push(district);
  });

  const assignedIds = new Set(mergedDistricts.flatMap((district) => district.routes.flatMap((route) => [...route.ministers, ...route.households].map((item) => item.id))));
  const ministers = [...state.unassignedMinisters];
  const households = [...state.unassignedHouseholds];
  existingRouteEntries.forEach(({ route }) => {
    [...route.ministers, ...route.households].forEach((item) => {
      if (assignedIds.has(item.id)) return;
      const bucket = route.ministers.includes(item) ? ministers : households;
      if (!bucket.some((candidate) => candidate.id === item.id)) { item.keepUnassigned = true; bucket.push(item); movedToUnassigned += 1; }
    });
  });
  state.districts = mergedDistricts;
  state.unassignedMinisters = ministers.filter((item, index, bucket) => !assignedIds.has(item.id) && bucket.findIndex((candidate) => candidate.id === item.id) === index);
  state.unassignedHouseholds = households.filter((item, index, bucket) => !assignedIds.has(item.id) && bucket.findIndex((candidate) => candidate.id === item.id) === index);
  return { preserved, addedItems, addedRoutes, movedToUnassigned };
}

async function handlePdf(file) {
  els.pdfStatus.textContent = "Parsing PDF...";
  try {
    const parsedDistricts = await parsePdf(file);
    const hadWorkspace = state.districts.length > 0;
    const summary = hadWorkspace ? mergePdfIntoWorkspace(parsedDistricts) : (() => { state.districts = parsedDistricts; return { preserved: 0, addedItems: parsedDistricts.reduce((sum, district) => sum + district.routes.reduce((routeSum, route) => routeSum + route.ministers.length + route.households.length, 0), 0), addedRoutes: parsedDistricts.reduce((sum, district) => sum + district.routes.length, 0) }; })();
    if (!hadWorkspace && !state.baseline) state.baseline = { sourceName: file.name, districts: snapshotDistricts(parsedDistricts) };
    state.pdfLoaded = true;
    markDirty();
    updateBaselineStatus();
    els.pdfStatus.textContent = `${file.name} · ${routeCount()} routes${hadWorkspace ? " refreshed" : ""}`;
    els.pdfStatus.classList.add("loaded");
    toast(hadWorkspace ? `PDF refreshed. Updated routes from the PDF, preserved ${summary.preserved} records and ${summary.movedToUnassigned} records moved to unassigned.` : `Parsed ${routeCount()} routes from the PDF.`);
    render();
  }
  catch (error) { console.error(error); els.pdfStatus.textContent = "Could not parse this PDF"; toast(error.message || "PDF parsing failed.", "error"); }
}

async function handleStartingPdf(file) {
  els.startingPdfStatus.textContent = "Parsing starting PDF...";
  try {
    const parsedDistricts = await parsePdf(file);
    const hadWorkspace = Boolean(state.districts.length || state.unassignedMinisters.length || state.unassignedHouseholds.length);
    if (!hadWorkspace) {
      state.districts = snapshotDistricts(parsedDistricts);
      state.pdfLoaded = true;
      els.pdfStatus.textContent = `${file.name} · ${routeCount()} routes`;
      els.pdfStatus.classList.add("loaded");
    }
    state.baseline = { sourceName: file.name, districts: snapshotDistricts(parsedDistricts) };
    markDirty();
    updateBaselineStatus();
    toast(hadWorkspace ? `Starting PDF loaded for comparison. The working diagram was not changed.` : `Starting PDF loaded as the working diagram and comparison baseline.`);
    render();
  } catch (error) {
    console.error(error);
    updateBaselineStatus();
    toast(error.message || "Starting PDF parsing failed.", "error");
  }
}

function comparisonRouteEntries(districts) {
  return (districts || []).flatMap((district) => (district.routes || []).map((route) => ({ district, route })));
}

function comparisonItemKeys(item, kind) {
  return [...new Set(pdfItemKeys(item, kind).filter(Boolean))];
}

function comparisonRouteScore(baseEntry, currentEntry) {
  const baseRoute = baseEntry.route;
  const currentRoute = currentEntry.route;
  let score = 0;
  let identityScore = 0;
  if (clean(baseRoute.id) && clean(baseRoute.id) === clean(currentRoute.id)) { score += 10000; identityScore += 10000; }
  const ministerNames = new Set(currentRoute.ministers.map((item) => normalize(item.name)).filter(Boolean));
  const sharedMinisters = baseRoute.ministers.filter((item) => ministerNames.has(normalize(item.name))).length;
  const sameMinisterSet = sharedMinisters > 0 && sharedMinisters === baseRoute.ministers.length && sharedMinisters === currentRoute.ministers.length;
  if (sameMinisterSet) { score += 10000; identityScore += 10000; }
  score += sharedMinisters * 1000;
  identityScore += sharedMinisters * 1000;
  const currentHouseholdKeys = new Set(currentRoute.households.flatMap((item) => comparisonItemKeys(item, "household")));
  const sharedHouseholds = baseRoute.households.filter((item) => comparisonItemKeys(item, "household").some((key) => currentHouseholdKeys.has(key))).length;
  score += sharedHouseholds * 100;
  identityScore += sharedHouseholds * 100;
  if (normalize(baseRoute.name) && normalize(baseRoute.name) === normalize(currentRoute.name)) { score += 25; identityScore += 25; }
  if (!identityScore) return 0;
  if (normalize(baseEntry.district.name) === normalize(currentEntry.district.name)) score += 5;
  return score;
}

function buildComparisonRoutePairs(baselineDistricts, currentDistricts) {
  const currentEntries = comparisonRouteEntries(currentDistricts);
  const baselineEntries = comparisonRouteEntries(baselineDistricts);
  const usedCurrent = new Set();
  const usedBaseline = new Set();
  const pairs = [];
  const candidates = [];
  baselineEntries.forEach((baseEntry, baseIndex) => currentEntries.forEach((currentEntry, currentIndex) => {
    const score = comparisonRouteScore(baseEntry, currentEntry);
    if (score > 0) candidates.push({ baseEntry, baseIndex, currentEntry, currentIndex, score });
  }));
  candidates.sort((left, right) => right.score - left.score);
  candidates.forEach((candidate) => {
    if (usedBaseline.has(candidate.baseIndex) || usedCurrent.has(candidate.currentIndex)) return;
    usedBaseline.add(candidate.baseIndex);
    usedCurrent.add(candidate.currentIndex);
    pairs.push({ id: `pair-${pairs.length + 1}`, baseline: candidate.baseEntry, current: { ...candidate.currentEntry, index: candidate.currentIndex } });
  });
  baselineEntries.forEach((baseEntry, index) => { if (!usedBaseline.has(index)) pairs.push({ id: `pair-${pairs.length + 1}`, baseline: baseEntry, current: null }); });
  currentEntries.forEach((currentEntry, index) => { if (!usedCurrent.has(index)) pairs.push({ id: `pair-${pairs.length + 1}`, baseline: null, current: { ...currentEntry, index } }); });
  return pairs;
}

function comparisonItemScore(baseEntry, currentEntry, kind, currentEntries = [], baselineEntries = []) {
  const baseItem = baseEntry.item;
  const currentItem = currentEntry.item;
  if (baseEntry.kind !== kind || currentEntry.kind !== kind) return 0;
  const baseKeys = comparisonItemKeys(baseItem, kind);
  const currentKeys = new Set(comparisonItemKeys(currentItem, kind));
  const shared = baseKeys.filter((key) => currentKeys.has(key));
  if (!shared.length) return 0;
  let score = shared.filter((key) => !key.startsWith("name:")).length * 100;
  const sameName = normalize(baseItem.name) && normalize(baseItem.name) === normalize(currentItem.name);
  const sameAddress = normalize(baseItem.address) && normalize(baseItem.address) === normalize(currentItem.address);
  if (sameName) score += 1000;
  if (sameAddress) score += 5000;
  if (kind === "household") {
    const baseMembers = (baseItem.members || []).map((member) => normalize(member.name)).filter(Boolean).sort().join("|");
    const currentMembers = (currentItem.members || []).map((member) => normalize(member.name)).filter(Boolean).sort().join("|");
    if (baseMembers && baseMembers === currentMembers) score += 7000;
  }
  const duplicateName = sameName && (
    currentEntries.filter((entry) => entry.kind === kind && normalize(entry.item.name) === normalize(baseItem.name)).length > 1
    || baselineEntries.filter((entry) => entry.kind === kind && normalize(entry.item.name) === normalize(baseItem.name)).length > 1
  );
  if (duplicateName && !sameAddress && !(kind === "household" && baseItem.members?.length && currentItem.members?.length && baseItem.members.map((member) => normalize(member.name)).sort().join("|") === currentItem.members.map((member) => normalize(member.name)).sort().join("|"))) return 0;
  return score;
}

function comparisonEntityEntries(districts) {
  return comparisonRouteEntries(districts).flatMap(({ district, route }) => [
    ...route.ministers.map((item) => ({ item, kind: "minister", district, route })),
    ...route.households.map((item) => ({ item, kind: "household", district, route })),
  ]);
}

function comparisonRouteLabel(entry) {
  if (!entry) return "Unassigned";
  return `${entry.district.name} · ${entry.route.name}`;
}

function comparisonPersonLabel(entry) {
  return entry.kind === "household" ? (entry.item.name || householdFirstNamesDisplay(entry.item)) : (entry.item.name || "Unnamed minister");
}

function comparisonActionName(item, kind) {
  const householdName = clean(item?.name) || "Unnamed household";
  if (kind !== "household") return householdName;
  const firstNames = [...new Set((item?.members || []).map(givenNameDisplay).filter(Boolean))];
  const firstNameText = firstNames.join(", ") || givenNameDisplay(householdName);
  if (!firstNameText) return householdName;
  const normalizedHouseholdName = normalize(householdName).replace(/[,.;]/g, " ");
  const alreadyIncluded = firstNames.length > 0 && firstNames.every((name) => normalizedHouseholdName.includes(normalize(name)));
  return alreadyIncluded ? householdName : `${householdName} (${firstNameText})`;
}

function buildComparison() {
  if (!state.baseline?.districts?.length) return { actions: [], pairs: [], summary: { moves: 0, adds: 0, removes: 0, routes: 0 }, missingBaseline: true };
  const baselineEntries = comparisonEntityEntries(state.baseline.districts);
  const currentEntries = comparisonEntityEntries(state.districts);
  const pairs = buildComparisonRoutePairs(state.baseline.districts, state.districts);
  const pairByRoute = new Map();
  pairs.forEach((pair) => {
    if (pair.baseline) pairByRoute.set(pair.baseline.route, pair);
    if (pair.current) pairByRoute.set(pair.current.route, pair);
  });
  const usedCurrent = new Set();
  const actions = [];
  const addAssignmentAction = (kind, item, from, to, action, identityItem = item) => {
    const subject = kind === "household" ? "Household" : "Minister";
    const name = item.name || "Unnamed";
    const displayName = comparisonActionName(item, kind);
    const prefix = action === "move" ? "Move" : action === "add" ? "Add" : "Remove";
    const text = action === "move" ? `${prefix} ${subject.toLowerCase()} ${displayName} from ${from} to ${to}.` : action === "add" ? `${prefix} ${subject.toLowerCase()} ${displayName} to ${to}.` : `${prefix} ${subject.toLowerCase()} ${displayName} from ${from}.`;
    actions.push({ type: action, kind, name, from, to, text, identityKey: comparisonItemKeys(identityItem, kind).join("||") || normalize(name) });
  };
  baselineEntries.forEach((baseEntry) => {
    let best = null;
    let bestScore = 0;
    currentEntries.forEach((currentEntry, index) => {
      if (usedCurrent.has(index)) return;
      const score = comparisonItemScore(baseEntry, currentEntry, baseEntry.kind, currentEntries, baselineEntries);
      if (score > bestScore) { best = { ...currentEntry, index }; bestScore = score; }
    });
    if (!best) {
      addAssignmentAction(baseEntry.kind, baseEntry.item, comparisonRouteLabel(baseEntry), "Unassigned", "remove");
      return;
    }
    usedCurrent.add(best.index);
    const basePair = pairByRoute.get(baseEntry.route);
    const currentPair = pairByRoute.get(best.route);
    if (!basePair || !currentPair || basePair.id !== currentPair.id) addAssignmentAction(baseEntry.kind, best.item, comparisonRouteLabel(baseEntry), comparisonRouteLabel(best), "move", baseEntry.item);
  });
  currentEntries.forEach((currentEntry, index) => {
    if (usedCurrent.has(index)) return;
    addAssignmentAction(currentEntry.kind, currentEntry.item, "Unassigned", comparisonRouteLabel(currentEntry), "add");
  });
  pairs.forEach((pair) => {
    if (pair.baseline && pair.current && normalize(pair.baseline.district.name) !== normalize(pair.current.district.name)) {
      actions.push({ type: "district-move", kind: "route", name: pair.current.route.name, from: pair.baseline.district.name, to: pair.current.district.name, text: `Move route ${pair.current.route.name} from ${pair.baseline.district.name} to ${pair.current.district.name}.` });
    }
  });
  const unmatchedRoutes = pairs.filter((pair) => !pair.baseline || !pair.current);
  unmatchedRoutes.forEach((pair) => {
    if (pair.current) actions.push({ type: "route-add", kind: "route", name: pair.current.route.name, from: "", to: comparisonRouteLabel(pair.current), text: `Create a route named ${pair.current.route.name} in ${pair.current.district.name}.` });
    else actions.push({ type: "route-remove", kind: "route", name: pair.baseline.route.name, from: comparisonRouteLabel(pair.baseline), to: "", text: `Dissolve or remove the ${pair.baseline.route.name} route in ${pair.baseline.district.name}.` });
  });
  const moveSources = new Set(actions.filter((action) => action.type === "move").flatMap((action) => [
    `${action.kind}|${action.from}|${action.identityKey}`,
    `${action.kind}|${action.from}|${normalize(action.name)}`,
  ]));
  const compactActions = actions.filter((action) => action.type !== "remove" || (!moveSources.has(`${action.kind}|${action.from}|${action.identityKey}`) && !moveSources.has(`${action.kind}|${action.from}|${normalize(action.name)}`)));
  const summary = {
    moves: compactActions.filter((action) => action.type === "move").length,
    adds: compactActions.filter((action) => action.type === "add").length,
    removes: compactActions.filter((action) => action.type === "remove").length,
    routes: compactActions.filter((action) => action.type === "route-add" || action.type === "route-remove" || action.type === "district-move").length,
  };
  return { actions: compactActions, pairs, summary, missingBaseline: false };
}

function comparisonRouteHtml(pair, side) {
  const entry = pair[side];
  if (!entry) return `<article class="comparison-route comparison-route-missing"><h4>${side === "baseline" ? "Route no longer present" : "New route"}</h4><p>${side === "baseline" ? esc(pair.baseline?.route.name || "Unnamed route") : esc(pair.current?.route.name || "Unnamed route")}</p></article>`;
  const route = entry.route;
  const district = entry.district;
  const items = [...route.ministers.map((item) => `Minister · ${esc(item.name)}`), ...route.households.map((item) => `Household · ${esc(item.name)}`)];
  return `<article class="comparison-route"><div class="comparison-route-heading"><div><span>${esc(district.name)}</span><h4>${esc(route.name)}</h4></div><strong>${route.ministers.length + route.households.length}</strong></div><ul>${items.length ? items.map((item) => `<li>${item}</li>`).join("") : "<li>Empty route</li>"}</ul></article>`;
}

function renderComparison() {
  const comparison = buildComparison();
  if (comparison.missingBaseline) {
    els.comparisonSubtitle.textContent = "Load the starting PDF to see the LCR actions needed to reproduce the working diagram.";
    els.comparisonSummary.innerHTML = `<div class="comparison-empty"><strong>No starting PDF loaded</strong><span>Use “Load starting PDF” and choose the original LCR route-list PDF. It will be used only as the comparison baseline.</span></div>`;
    els.comparisonActionList.innerHTML = "";
    els.comparisonColumns.innerHTML = "";
    return comparison;
  }
  els.comparisonSubtitle.textContent = `Comparing ${baselineLabel()} with the current working diagram.`;
  els.comparisonSummary.innerHTML = [
    [comparison.summary.moves, "moves"],
    [comparison.summary.adds, "new assignments"],
    [comparison.summary.removes, "removed assignments"],
    [comparison.summary.routes, "route changes"],
  ].map(([value, label]) => `<div class="comparison-stat"><strong>${value}</strong><span>${label}</span></div>`).join("");
  els.comparisonActionList.innerHTML = comparison.actions.length ? `<ol>${comparison.actions.map((action) => `<li><span class="comparison-action-type ${action.type}">${action.type.replace("route-", "route ")}</span><span>${esc(action.text)}</span></li>`).join("")}</ol>` : `<div class="comparison-empty"><strong>No LCR assignment changes</strong><span>The working diagram already matches the starting PDF.</span></div>`;
  els.comparisonColumns.innerHTML = `<div class="comparison-column"><div class="comparison-column-heading"><span class="section-kicker">Starting PDF</span><strong>${esc(baselineLabel())}</strong></div>${comparison.pairs.filter((pair) => pair.baseline).map((pair) => comparisonRouteHtml(pair, "baseline")).join("")}</div><div class="comparison-column"><div class="comparison-column-heading"><span class="section-kicker">Working diagram</span><strong>Current state</strong></div>${comparison.pairs.filter((pair) => pair.current).map((pair) => comparisonRouteHtml(pair, "current")).join("")}</div>`;
  return comparison;
}

function openComparison() {
  renderComparison();
  els.comparisonBackdrop.classList.remove("hidden");
}

function closeComparison() { els.comparisonBackdrop.classList.add("hidden"); }

function downloadComparisonActions() {
  const comparison = buildComparison();
  if (comparison.missingBaseline) { toast("Load the starting PDF before downloading LCR actions.", "error"); return; }
  const lines = [
    "Ministering Visualizer — LCR action list",
    `Starting PDF: ${baselineLabel()}`,
    `Generated: ${new Date().toLocaleString()}`,
    "",
    ...(comparison.actions.length ? comparison.actions.map((action, index) => `${index + 1}. ${action.text}`) : ["No LCR assignment changes. The working diagram matches the starting PDF."]),
  ];
  const blob = new Blob([lines.join("\n")], { type: "text/plain;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = "lcr-actions.txt";
  document.body.appendChild(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
  toast("LCR action list downloaded.");
}

async function handleWorkbook(file, restoreProgress = false) {
  els.xlsxStatus.textContent = "Reading workbook...";
  try {
    const parsed = await parseWorkbook(file);
    if (parsed.savedState && restoreProgress) {
      restoreSavedState(parsed.savedState);
      state.workbookLoaded = true;
      els.xlsxStatus.textContent = `${file.name} · saved progress restored`;
      els.xlsxStatus.classList.add("loaded");
      toast("Saved progress restored.");
    } else {
      const importedMinisters = parsed.ministers || parsed.savedState?.unassignedMinisters || [];
      const importedHouseholds = parsed.households || parsed.savedState?.unassignedHouseholds || [];
      const ministers = parsed.hasMinisterSheet ? reconcileBucket(importedMinisters, state.unassignedMinisters, "minister") : { items: state.unassignedMinisters, removed: 0 };
      const households = parsed.hasHouseholdSheet ? reconcileBucket(importedHouseholds, state.unassignedHouseholds, "household") : { items: state.unassignedHouseholds, removed: 0 };
      state.unassignedMinisters = ministers.items;
      state.unassignedHouseholds = households.items;
      state.workbookLoaded = true;
      markDirty();
      els.xlsxStatus.textContent = `${file.name} · ${parsed.sheetNames.length} tabs`;
      els.xlsxStatus.classList.add("loaded");
      const protectedCount = (ministers.protected || 0) + (households.protected || 0);
      const removed = [];
      if (ministers.removed) removed.push(`${ministers.removed} minister${ministers.removed === 1 ? "" : "s"}`);
      if (households.removed) removed.push(`${households.removed} household${households.removed === 1 ? "" : "s"}`);
      toast(`Imported ${importedMinisters.length} ministers and ${importedHouseholds.length} households.${removed.length ? ` Removed ${removed.join(" and ")} no longer in the list.` : " Existing records matched."}${protectedCount ? ` Kept ${protectedCount} manually retained record${protectedCount === 1 ? "" : "s"}.` : ""}`);
    }
    render();
  }
  catch (error) { console.error(error); els.xlsxStatus.textContent = "Could not read this workbook"; toast(error.message || "Workbook import failed.", "error"); }
}

function styleExportSheet(sheet, options = {}) {
  if (!sheet["!ref"]) return;
  const range = spreadsheetLib.utils.decode_range(sheet["!ref"]);
  const headerFill = "1F4D43";
  const bodyFill = "FFFFFF";
  const stripeFill = "F2F7F4";
  const borderColor = "D9E5DE";
  const headerStyle = {
    fill: { patternType: "solid", fgColor: { rgb: headerFill } },
    font: { name: "Arial", sz: 10, bold: true, color: { rgb: "FFFFFF" } },
    alignment: { horizontal: "center", vertical: "center", wrapText: true },
    border: { bottom: { style: "medium", color: { rgb: "173A32" } } },
  };
  const baseBodyStyle = {
    font: { name: "Arial", sz: 10, color: { rgb: "20332D" } },
    alignment: { vertical: "center" },
    border: { bottom: { style: "thin", color: { rgb: borderColor } } },
  };
  for (let column = range.s.c; column <= range.e.c; column += 1) {
    const address = spreadsheetLib.utils.encode_cell({ r: 0, c: column });
    const cell = sheet[address] || { t: "s", v: "" };
    cell.s = headerStyle;
    sheet[address] = cell;
  }
  for (let row = 1; row <= range.e.r; row += 1) {
    for (let column = range.s.c; column <= range.e.c; column += 1) {
      const address = spreadsheetLib.utils.encode_cell({ r: row, c: column });
      const cell = sheet[address];
      if (!cell) continue;
      const fill = row % 2 === 0 ? stripeFill : bodyFill;
      cell.s = { ...baseBodyStyle, fill: { patternType: "solid", fgColor: { rgb: fill } } };
      if (options.centerColumns?.includes(column)) cell.s.alignment = { horizontal: "center", vertical: "center" };
      if (column === options.assignColumn) {
        const statusColors = { Must: "FCE4E4", Should: "FFF1D6", Nice: "E5F3EB", No: "ECEFF1" };
        const statusColor = statusColors[String(cell.v || "")];
        if (statusColor) cell.s.fill = { patternType: "solid", fgColor: { rgb: statusColor } };
      }
      if (options.yesNoColumns?.includes(column)) {
        const value = String(cell.v || "").toLowerCase();
        if (value === "yes") cell.s.fill = { patternType: "solid", fgColor: { rgb: "E5F3EB" } };
        if (value === "no") cell.s.fill = { patternType: "solid", fgColor: { rgb: "ECEFF1" } };
      }
      if (column === options.highNeedsColumn && String(cell.v || "").toLowerCase() === "yes") {
        cell.s.fill = { patternType: "solid", fgColor: { rgb: "FCE4E4" } };
        cell.s.font = { name: "Arial", sz: 10, bold: true, color: { rgb: "A52A2A" } };
      }
    }
  }
  sheet["!cols"] = (options.widths || []).map((wch, index) => ({ wch, ...(options.hiddenColumns?.includes(index) ? { hidden: true } : {}) }));
  sheet["!rows"] = Array.from({ length: range.e.r + 1 }, (_, row) => ({ hpt: row === 0 ? 25 : 21 }));
  sheet["!autofilter"] = { ref: spreadsheetLib.utils.encode_range(range) };
  sheet["!freeze"] = { xSplit: 0, ySplit: 1, topLeftCell: "A2", activePane: "bottomRight", state: "frozen" };
  if (options.tabColor) sheet["!tabColor"] = { rgb: options.tabColor };
}

function saveWorkbookFile(workbook) {
  try {
    const bytes = spreadsheetLib.write(workbook, { bookType: "xlsx", type: "array", cellStyles: true });
    const blob = new Blob([bytes], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    const now = new Date();
    const pad = (value) => String(value).padStart(2, "0");
    const timestamp = `${pad(now.getMonth() + 1)}-${pad(now.getDate())}-${String(now.getFullYear()).slice(-2)}-${pad(now.getHours())}${pad(now.getMinutes())}`;
    link.download = `ministering-progress-${timestamp}.xlsx`;
    document.body.appendChild(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    return true;
  } catch (error) {
    console.error("Workbook export failed", error);
    toast(error.message || "Could not create the progress workbook.", "error");
    return false;
  }
}

function downloadWorkbook() {
  if (!state.districts.length && !state.unassignedMinisters.length && !state.unassignedHouseholds.length) { toast("Load data before exporting.", "error"); return; }
  const assignmentRows = allRoutes().flatMap((route) => {
    const district = routeDistrict(route.id)?.name || "";
    const households = route.households.length ? route.households : [{ name: "", address: "", highNeeds: false, members: [] }];
    return households.map((household) => ({ District: district, Route: route.name, Notes: route.notes || "", Locked: route.locked ? "Yes" : "No", Ministers: route.ministers.map((minister) => minister.name).join(" & "), Household: household.name, Assign: household.assign || "", Address: household.address || "", HighNeeds: household.highNeeds ? "Yes" : "No", HouseholdMembers: (household.members || []).map((member) => member.name).join(" | "), RouteId: route.id }));
  });
  const ministerRows = state.unassignedMinisters.map((minister) => ({ Name: minister.name, Age: minister.age || "", Address: minister.address || "", Ready: minister.ready ? "Yes" : "No", Keep: minister.keepUnassigned ? "Yes" : "No" }));
  const householdRows = state.unassignedHouseholds.map((household) => ({ Name: household.name, Assign: household.assign || "", Address: household.address || "", HighNeeds: household.highNeeds ? "Yes" : "No", Ready: household.ready ? "Yes" : "No", Keep: household.keepUnassigned ? "Yes" : "No" }));
  const workbook = spreadsheetLib.utils.book_new();
  spreadsheetLib.utils.book_append_sheet(workbook, spreadsheetLib.utils.json_to_sheet(assignmentRows, { header: ["District", "Route", "Notes", "Locked", "Ministers", "Household", "Assign", "Address", "HighNeeds", "HouseholdMembers", "RouteId"] }), "Assignments");
  spreadsheetLib.utils.book_append_sheet(workbook, spreadsheetLib.utils.json_to_sheet(ministerRows, { header: ["Name", "Age", "Address", "Ready", "Keep"] }), "Unassigned Ministers");
  spreadsheetLib.utils.book_append_sheet(workbook, spreadsheetLib.utils.json_to_sheet(householdRows, { header: ["Name", "Assign", "Address", "HighNeeds", "Ready", "Keep"] }), "Unassigned Households");
  const savedState = {
    version: 1,
    districts: state.districts,
    unassignedMinisters: state.unassignedMinisters,
    unassignedHouseholds: state.unassignedHouseholds,
    baseline: state.baseline ? { sourceName: state.baseline.sourceName, districts: state.baseline.districts } : null,
    bucketViews: state.bucketViews,
    bucketPanels: state.bucketPanels,
    bucketFilters: state.bucketFilters,
    filters: state.filters,
  };
  const serializedState = JSON.stringify(savedState);
  const progressRows = [];
  for (let index = 0; index < serializedState.length; index += 30000) progressRows.push({ State: serializedState.slice(index, index + 30000) });
  spreadsheetLib.utils.book_append_sheet(workbook, spreadsheetLib.utils.json_to_sheet(progressRows), "Progress");
  const comparison = buildComparison();
  const actionRows = comparison.missingBaseline
    ? [{ Type: "Setup", Action: "Load the starting PDF in the comparison control before generating LCR actions." }]
    : (comparison.actions.length ? comparison.actions.map((action) => ({ Type: action.type, Category: action.kind, Action: action.text, From: action.from, To: action.to })) : [{ Type: "None", Category: "", Action: "No LCR assignment changes. The working diagram matches the starting PDF.", From: "", To: "" }]);
  spreadsheetLib.utils.book_append_sheet(workbook, spreadsheetLib.utils.json_to_sheet(actionRows, { header: ["Type", "Category", "Action", "From", "To"] }), "LCR Actions");
  styleExportSheet(workbook.Sheets.Assignments, {
    widths: [15, 26, 42, 10, 34, 26, 12, 34, 12, 48, 24],
    centerColumns: [3, 6, 8],
    assignColumn: 6,
    highNeedsColumn: 8,
    yesNoColumns: [3, 8],
    hiddenColumns: [10],
    tabColor: "1F4D43",
  });
  styleExportSheet(workbook.Sheets["Unassigned Ministers"], {
    widths: [32, 8, 36, 12, 12],
    centerColumns: [1, 3, 4],
    yesNoColumns: [3, 4],
    tabColor: "547A69",
  });
  styleExportSheet(workbook.Sheets["Unassigned Households"], {
    widths: [36, 12, 36, 12, 12, 12],
    centerColumns: [1, 3, 4, 5],
    assignColumn: 1,
    highNeedsColumn: 3,
    yesNoColumns: [3, 4, 5],
    tabColor: "C28A46",
  });
  styleExportSheet(workbook.Sheets.Progress, {
    widths: [36],
    tabColor: "8A9891",
  });
  styleExportSheet(workbook.Sheets["LCR Actions"], {
    widths: [16, 16, 72, 36, 36],
    tabColor: "C28A46",
  });
  if (!saveWorkbookFile(workbook)) return;
  state.isDirty = false;
  updateSaveStatus();
  toast("Progress saved to workbook.");
}

function resetWorkspace() { const hadData = state.districts.length || state.unassignedMinisters.length || state.unassignedHouseholds.length || state.baseline; state.districts = []; state.unassignedMinisters = []; state.unassignedHouseholds = []; state.baseline = null; state.pdfLoaded = false; state.workbookLoaded = false; if (hadData) markDirty(); else { state.isDirty = false; updateSaveStatus(); } els.pdfStatus.textContent = "No PDF loaded"; els.xlsxStatus.textContent = "No workbook loaded"; els.pdfStatus.classList.remove("loaded"); els.xlsxStatus.classList.remove("loaded"); updateBaselineStatus(); render(); toast("Workspace cleared."); }

function bindFileDrop(dropzone, input, handler) { dropzone.addEventListener("dragover", (event) => { event.preventDefault(); dropzone.classList.add("is-dragover"); }); dropzone.addEventListener("dragleave", () => dropzone.classList.remove("is-dragover")); dropzone.addEventListener("drop", (event) => { event.preventDefault(); dropzone.classList.remove("is-dragover"); const file = event.dataTransfer.files[0]; if (file) handler(file); }); input.addEventListener("change", () => { if (input.files[0]) handler(input.files[0]); }); }

document.querySelectorAll("[data-file-target]").forEach((button) => button.addEventListener("click", () => $(button.dataset.fileTarget).click()));
bindFileDrop(els.pdfDropzone, els.pdfInput, handlePdf);
bindFileDrop(els.xlsxDropzone, els.xlsxInput, handleWorkbook);
els.startingPdfButton.addEventListener("click", () => els.startingPdfInput.click());
els.startingPdfInput.addEventListener("change", () => { if (els.startingPdfInput.files[0]) handleStartingPdf(els.startingPdfInput.files[0]); });
$("load-progress-button").addEventListener("click", () => els.progressInput.click());
els.progressInput.addEventListener("change", () => { if (els.progressInput.files[0]) handleWorkbook(els.progressInput.files[0], true); });
$("export-button").addEventListener("click", downloadWorkbook);
$("compare-button").addEventListener("click", openComparison);
$("comparison-close").addEventListener("click", closeComparison);
$("comparison-close-bottom").addEventListener("click", closeComparison);
$("download-actions-button").addEventListener("click", downloadComparisonActions);
els.comparisonBackdrop.addEventListener("click", (event) => { if (event.target === els.comparisonBackdrop) closeComparison(); });
$("reset-button").addEventListener("click", openClearWorkspace);
els.search.addEventListener("input", () => { state.filters.search = els.search.value; renderDiagram(); });
els.district.addEventListener("change", () => { state.filters.district = els.district.value; renderDiagram(); });
els.householdFilterButton.addEventListener("click", () => {
  const isOpen = !els.householdFilterPopover.classList.contains("hidden");
  els.householdFilterPopover.classList.toggle("hidden", isOpen);
  els.householdFilterButton.setAttribute("aria-expanded", String(!isOpen));
});
document.querySelectorAll("[data-household-filter]").forEach((control) => control.addEventListener("change", () => {
  const value = control.dataset.householdFilter;
  const selected = householdFilterValues(state.filters.households);
  if (value === "all") {
    state.filters.householdsAny = control.checked;
    if (control.checked) state.filters.households = [];
  } else {
    state.filters.householdsAny = false;
    state.filters.households = control.checked ? [...new Set([...selected, value])] : selected.filter((item) => item !== value);
  }
  syncHouseholdFilterControl();
  renderDiagram();
}));
document.addEventListener("click", (event) => {
  if (!els.householdFilterMenu.contains(event.target)) {
    els.householdFilterPopover.classList.add("hidden");
    els.householdFilterButton.setAttribute("aria-expanded", "false");
  }
});
els.householdSort.addEventListener("change", () => { state.filters.sort = els.householdSort.value; renderDiagram(); });
els.collapseHouseholds.addEventListener("change", () => { state.filters.collapseHouseholds = els.collapseHouseholds.checked; renderDiagram(); });
els.modalCancel.addEventListener("click", closeModal);
els.modalBackdrop.addEventListener("click", (event) => { if (event.target === els.modalBackdrop) closeModal(); });
els.mapClose.addEventListener("click", closeMap);
els.mapBackdrop.addEventListener("click", (event) => { if (event.target === els.mapBackdrop) closeMap(); });
els.ministerSearch.addEventListener("input", renderBuckets);
els.householdSearch.addEventListener("input", renderBuckets);
els.householdAssignFilter.addEventListener("change", () => { state.bucketFilters.householdAssign = els.householdAssignFilter.value; renderBuckets(); });
document.querySelectorAll("[data-panel-fullscreen]").forEach((button) => button.addEventListener("click", () => togglePanelFullscreen(button.dataset.panelFullscreen)));
document.querySelectorAll("[data-panel-expand]").forEach((button) => button.addEventListener("click", () => {
  const panel = button.dataset.panelExpand;
  state.bucketPanels[panel] = !state.bucketPanels[panel];
  renderBuckets();
}));
document.addEventListener("fullscreenchange", updatePanelFullscreenButtons);
const helpView = $("how-to-view");
const helpLightbox = $("app-help-lightbox");
const helpLightboxImage = $("app-help-lightbox-image");
function closeHelpLightbox() {
  helpLightbox?.classList.add("hidden");
  if (helpLightboxImage) helpLightboxImage.removeAttribute("src");
}
function initHelpLightbox() {
  if (!helpView || helpView.dataset.lightboxBound === "true") return;
  helpView.dataset.lightboxBound = "true";
  helpView.querySelectorAll(".help-image-pair img, .help-image-wide img").forEach((image) => {
    image.classList.add("is-zoomable");
    image.tabIndex = 0;
    image.setAttribute("role", "button");
    image.setAttribute("aria-label", "Open screenshot full screen");
    const open = () => {
      helpLightboxImage.src = image.currentSrc || image.src;
      helpLightboxImage.alt = image.alt;
      helpLightbox.classList.remove("hidden");
    };
    image.addEventListener("click", open);
    image.addEventListener("keydown", (event) => {
      if (event.key === "Enter" || event.key === " ") { event.preventDefault(); open(); }
    });
  });
  $("app-help-lightbox-close").addEventListener("click", closeHelpLightbox);
  helpLightbox.addEventListener("click", (event) => { if (event.target === helpLightbox) closeHelpLightbox(); });
}
function setHelpView(open, updateHistory = true) {
  if (!helpView) return;
  if (open) {
    initHelpLightbox();
    helpView.classList.remove("hidden");
    if (updateHistory && location.hash !== "#how-to") history.pushState({}, "", "#how-to");
  } else {
    closeHelpLightbox();
    helpView.classList.add("hidden");
    if (updateHistory && location.hash) history.pushState({}, "", `${location.pathname}${location.search}`);
  }
}
document.querySelectorAll("[data-open-help]").forEach((link) => link.addEventListener("click", (event) => { event.preventDefault(); setHelpView(true); }));
document.querySelectorAll("[data-close-help]").forEach((link) => link.addEventListener("click", (event) => { event.preventDefault(); setHelpView(false); }));
helpView?.querySelectorAll(".help-quick-links a").forEach((link) => link.addEventListener("click", (event) => {
  event.preventDefault();
  document.querySelector(link.getAttribute("href"))?.scrollIntoView({ behavior: "smooth", block: "start" });
}));
window.addEventListener("hashchange", () => setHelpView(location.hash === "#how-to", false));
window.addEventListener("popstate", () => setHelpView(location.hash === "#how-to", false));
document.addEventListener("keydown", (event) => {
  if (event.key !== "Escape") return;
  if (document.fullscreenElement) document.exitFullscreen().catch(() => {});
  else if (els.comparisonBackdrop && !els.comparisonBackdrop.classList.contains("hidden")) closeComparison();
  else if (helpLightbox && !helpLightbox.classList.contains("hidden")) closeHelpLightbox();
  else if (helpView && !helpView.classList.contains("hidden")) setHelpView(false);
});
window.addEventListener("beforeunload", (event) => { if (!state.isDirty) return; event.preventDefault(); event.returnValue = ""; });

render();
syncHouseholdFilterControl();
els.collapseHouseholds.checked = Boolean(state.filters.collapseHouseholds);
updateBaselineStatus();
updateSaveStatus();
if (location.hash === "#how-to") setHelpView(true, false);
