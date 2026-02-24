/* Planning (Excel-like) — app.js (manual Save, NO locking, editable later)
   ----------------------------------------------------------------------
   - NO auto-save
   - Dropdown changes only mark "Unsaved"
   - Save button "locks in" today by updating WorkLog for today:
       • removes existing WorkLog entries for today's date
       • writes the current assignments for today's date
     (so you can edit later and re-save without duplicates)
   - Skill matrix uses WorkLog history
   - EU date format dd/mm/yyyy for display
*/

"use strict";

const KEY = "planning_excel_like_v3";
const BACKUP_KEY = "planning_backups_v1";
const MAX_BACKUPS = 20;
const MAX_WEEK_DRAFTS = 26; // keep at most ~6 months of weekly drafts in memory/localStorage
const AUTOSAVE_DELAY_MS = 800;
const AVATAR_BASE = "avatars/";
const API_BASE = (location.origin && location.origin !== "null" && location.origin !== "file://")
    ? location.origin
    : "http://127.0.0.1:3001";

/* =========================
   Defaults
========================= */
function defaultState() {
    return {
        // Single selected day view
        weekStartISO: isoToday(),
        defaultWeekMode: "current",
        defaultWeekFixedISO: isoToday(),
        days: ["Day"],
        shifts: [],
        stations: [],
        matrixStations: [],
        peopleAvatars: {},
        absentPeople: [],
        groups: [],

        // placeholder first entry; displayed as blank in dropdown
        people: ["------"],
        peopleCaseMode: "none",
        enforceUniquePeople: true,

        // assignments[stationIndex][shiftIndex][dayIndex] = person
        assignments: [],

        // WorkLog entries: {dateISO, station, shift, person}
        workLog: [],

        // per-week draft (not yet logged to WorkLog): { [weekStartISO]: assignments[][][] }
        weekDrafts: {},

        heatThresholds: { green: 2, amber: 3 },
        adminPassword: "admin",
        adminIdleMinutes: 10
    };
}

/* =========================
   Global state
========================= */
let state = defaultState();
(async () => {
    try {
        state = await load();
        ensureShape();
        syncWorkLogFromDrafts();
        applyDefaultWeekIfNeeded();
        if (assignmentsAllBlank(state.assignments)) {
            state.assignments = loadWeekAssignments(state.weekStartISO);
        }
        renderAll();
        setStatus("Saved");
    } catch (err) {
        console.error("Initial load failed; showing install page", err);
        showInstallPage();
    }
})();

let isDirty = false;
let isAdminUnlocked = false;
let adminIdleTimer = null;
let lastAdminUnlock = 0;
let autoSaveTimer = null;
let avatarListPromise = null;
let personPickerEl = null;
let personPickerCleanup = null;
let shiftMenuEl = null;
let shiftMenuCleanup = null;
const dragState = { person: null, from: null, rowFrom: null, groupFrom: null };

function adminBarEl() {
    return document.getElementById("adminBar");
}
function isAdminBarVisible() {
    const el = adminBarEl();
    return !!el && !el.classList.contains("hidden");
}
function showAdminBar() {
    const el = adminBarEl();
    if (el) el.classList.remove("hidden");
    document.body.classList.add("admin-visible");
    renderAll();
    renderBackups();
    if (appTitleEl) {
        appTitleEl.contentEditable = "true";
        appTitleEl.classList.add("editable");
        appTitleEl.addEventListener("input", handleTitleEdit);
        appTitleEl.addEventListener("blur", handleTitleBlur);
    }
    document.querySelectorAll(".add-card").forEach(el => el.style.display = "");
}
function hideAdminBar() {
    const el = adminBarEl();
    if (el) el.classList.add("hidden");
    document.body.classList.remove("admin-visible");
    if (appTitleEl) {
        appTitleEl.contentEditable = "false";
        appTitleEl.classList.remove("editable");
        appTitleEl.removeEventListener("input", handleTitleEdit);
        appTitleEl.removeEventListener("blur", handleTitleBlur);
    }
    document.querySelectorAll(".add-card").forEach(el => el.style.display = "none");
    renderAll(); // rebuild lists without admin-only controls
}

/* =========================
   Wire up events
========================= */
document.querySelectorAll(".tab").forEach(t => {
    t.addEventListener("click", () => {
        document.querySelectorAll(".tab").forEach(x => x.classList.remove("active"));
        const target = t.dataset.tab;
        if (target === "admin") {
            if (isAdminBarVisible()) {
                hideAdminBar();
                document.querySelector('[data-tab="planning"]')?.classList.add("active");
                return;
            }
            if (!ensureAdminAccess()) return;
            showAdminBar();
            t.classList.add("active");
            return;
        }
        t.classList.add("active");
        hideAdminBar();
        showTab(target);
    });
});

const currentDayTab = document.getElementById("currentDay");
if (currentDayTab) {
    currentDayTab.style.cursor = "pointer";
    currentDayTab.addEventListener("click", () => {
        openDateModal();
    });
}

const flipSheetBtn = document.getElementById("btnFlipSheet");
const flipSheetCheckbox = document.querySelector("#btnFlipSheet input[type=\"checkbox\"]");
const sheetEl = document.querySelector(".sheet");
if (flipSheetBtn && sheetEl) {
    const updateFlipLabel = () => {
        const flipped = sheetEl.classList.contains("flipped");
        flipSheetBtn.setAttribute("aria-pressed", flipped ? "true" : "false");
        flipSheetBtn.setAttribute("aria-label", flipped ? "Show planning" : "Show skill matrix");
        if (flipSheetCheckbox) flipSheetCheckbox.checked = flipped;
    };
    const toggleSheet = () => {
        sheetEl.classList.toggle("flipped");
        if (sheetEl.classList.contains("flipped")) {
            renderMatrix();
        }
        syncSheetHeight();
        updateFlipLabel();
    };
    flipSheetBtn.addEventListener("click", toggleSheet);
    flipSheetCheckbox?.addEventListener("change", toggleSheet);
    flipSheetBtn.addEventListener("keydown", e => {
        if (e.key === " " || e.key === "Enter") {
            e.preventDefault();
            toggleSheet();
        }
    });
    updateFlipLabel();
}

// Clear Week and Save Week buttons removed

const btnAddPerson = document.getElementById("btnAddPerson");
if (btnAddPerson) {
    btnAddPerson.classList.add("admin-only");
    btnAddPerson.addEventListener("click", () => {
        const inp = document.getElementById("personInput");
        const raw = (inp?.value || "").trim();
        const cleaned = raw.replace(/[^a-zA-Z\s]/g, "").replace(/\s+/g, " ");
        if (!cleaned) return;
        const cased = toTitleCase(cleaned);
        const normalized = state.people.map(x => (x || "").trim().toLowerCase());
        if (state.enforceUniquePeople && normalized.includes(cased.toLowerCase())) {
            if (inp) inp.value = "";
            return;
        }

        state.people.push(cased);
        if (inp) inp.value = "";

        // People list is “configuration” -> persist immediately
        save();
        renderAll();
        populateMergeSelects();

    });
}

const btnAddPersonAdmin = document.getElementById("btnAddPersonAdmin");
if (btnAddPersonAdmin) {
    btnAddPersonAdmin.addEventListener("click", () => {
        const inp = document.getElementById("personInputAdmin");
        const raw = (inp?.value || "").trim();
        const cleaned = raw.replace(/[^a-zA-Z\\s]/g, "").replace(/\\s+/g, " ");
        if (!cleaned) return;
        const cased = toTitleCase(cleaned);
        const normalized = state.people.map(x => (x || "").trim().toLowerCase());
        if (state.enforceUniquePeople && normalized.includes(cased.toLowerCase())) {
            if (inp) inp.value = "";
            return;
        }

        state.people.push(cased);
        if (inp) inp.value = "";

        save();
        renderAll();
    });
}

const btnAddGroup = document.getElementById("btnAddGroup");
if (btnAddGroup) {
    btnAddGroup.addEventListener("click", () => {
        const inp = document.getElementById("groupInput");
        const raw = (inp?.value || "").trim();
        if (!raw) return;
        const label = toTitleCase(raw);
        if (!Array.isArray(state.groups)) state.groups = [];
        const exists = state.groups.some(g => (g.label || "").toLowerCase() === label.toLowerCase());
        if (!exists) {
            state.groups.push({ id: `group-${slugify(label)}-${Date.now().toString(36).slice(-4)}`, label, stationIds: [] });
            save();
            renderGroups();
        }
        if (inp) inp.value = "";
    });
}

const btnClearLog = document.getElementById("btnClearLog");
if (btnClearLog) {
    btnClearLog.addEventListener("click", () => {
        if (!confirm("Clear WorkLog? This resets skill history.")) return;
        state.workLog = [];
        state.weekDrafts = {};
        save(); // explicit
        renderAll();
    });
}

const btnReset = document.getElementById("btnReset");
if (btnReset) {
    btnReset.addEventListener("click", async () => {
        if (!confirm("Reset everything? This clears the data file and local drafts.")) return;
        try {
            await fetch(API_BASE + "/reset", { method: "POST" });
        } catch {
            // server might be offline; continue with local cleanup
        }
        try {
            localStorage.removeItem(KEY);
            localStorage.removeItem(BACKUP_KEY);
        } catch {
            // ignore
        }
        location.reload();
    });
}

const btnBackupNow = document.getElementById("btnBackupNow");
if (btnBackupNow) {
    btnBackupNow.addEventListener("click", () => {
        pushBackup("Manual");
        renderBackups();
        alert("Backup saved locally.");
    });
}

const btnRestoreBackup = document.getElementById("btnRestoreBackup");
const backupSelect = document.getElementById("backupSelect");
if (btnRestoreBackup && backupSelect) {
    btnRestoreBackup.addEventListener("click", () => {
        const ts = backupSelect.value;
        if (!ts) return;
        if (!confirm("Restore this backup? Current unsaved changes will be lost.")) return;
        const restored = restoreBackup(ts);
        if (restored) {
            state = restored;
            ensureShape();
            renderAll();
            setStatus("Restored backup");
        } else {
            alert("Backup missing or invalid.");
        }
    });
}

const btnHideAdminBar = document.getElementById("btnHideAdminBar");
if (btnHideAdminBar) {
    btnHideAdminBar.addEventListener("click", () => {
        hideAdminBar();
        document.querySelector('[data-tab="admin"]')?.classList.remove("active");
        document.querySelector('[data-tab="planning"]')?.classList.add("active");
    });
}

const absentSlot = document.getElementById("absentSlot");
const absentListEl = document.getElementById("absentList");

const toolbar = document.getElementById("toolbar");
const toolbarToggle = document.getElementById("toolbarToggle");
const btnToggleAdminToolbar = document.getElementById("btnToggleAdminToolbar");
const btnOpenSuggestions = document.getElementById("btnOpenSuggestions");
const btnOpenWorklog = document.getElementById("btnOpenWorklog");
const themeToggle = document.getElementById("themeToggle");
const themeToggleCheckbox = document.querySelector("#themeToggle input[type=\"checkbox\"]");

const applyTheme = (mode) => {
    const isLight = mode === "light";
    document.body.classList.toggle("theme-light", isLight);
    if (themeToggle) themeToggle.setAttribute("aria-pressed", isLight ? "true" : "false");
    if (themeToggleCheckbox) themeToggleCheckbox.checked = isLight;
    const themeLabel = document.querySelector("#themeToggle .theme-label");
    if (themeLabel) themeLabel.textContent = isLight ? "Light" : "Dark";
    try {
        localStorage.setItem("theme", isLight ? "light" : "dark");
    } catch (_) { /* storage blocked */ }
};

if (themeToggle) {
    const storedTheme = (() => {
        try { return localStorage.getItem("theme"); } catch (_) { return null; }
    })();
    applyTheme(storedTheme === "light" ? "light" : "dark");
    const flipTheme = () => {
        const next = document.body.classList.contains("theme-light") ? "dark" : "light";
        applyTheme(next);
    };
    themeToggle.addEventListener("click", flipTheme);
    themeToggleCheckbox?.addEventListener("change", flipTheme);
    themeToggle.addEventListener("keydown", (e) => {
        if (e.key === " " || e.key === "Enter") {
            e.preventDefault();
            flipTheme();
        }
    });
}
if (toolbar && toolbarToggle) {
    toolbarToggle.addEventListener("click", () => {
        toolbar.classList.toggle("expanded");
        toolbar.classList.toggle("collapsed");
    });
}
if (btnOpenSuggestions) {
    btnOpenSuggestions.addEventListener("click", () => {
        openSuggestionsModal();
    });
}
if (btnOpenWorklog) {
    btnOpenWorklog.addEventListener("click", () => {
        openWorklogModal();
    });
}
if (btnToggleAdminToolbar) {
    btnToggleAdminToolbar.addEventListener("click", () => {
        const adminTab = document.querySelector('[data-tab="admin"]');
        if (!adminTab) return;
        adminTab.click();
    });
}

if (absentSlot) {
    absentSlot.addEventListener("click", (e) => {
        e.stopPropagation();
        openPersonPicker(absentSlot, (name) => {
            if (!name) return;
            if (!Array.isArray(state.absentPeople)) state.absentPeople = [];
            if (!state.absentPeople.includes(name)) state.absentPeople.push(name);
            // remove from active assignments
            for (let s = 0; s < state.assignments.length; s++) {
                for (let h = 0; h < (state.assignments[s] || []).length; h++) {
                    for (let d = 0; d < (state.assignments[s][h] || []).length; d++) {
                        const cell = state.assignments[s][h][d];
                        if (Array.isArray(cell)) {
                            state.assignments[s][h][d] = cell.filter(p => p !== name);
                        } else if (cell === name) {
                            state.assignments[s][h][d] = [];
                        }
                    }
                }
            }
            save();
            renderAbsent();
            renderPeople();
            renderStations();
        }, e);
    });
}

/* =========================
   Admin: People + Stations
========================= */
function syncPeopleUI() {
    const enforceUniqueToggle = document.getElementById("enforceUnique");
    if (enforceUniqueToggle) enforceUniqueToggle.checked = !!state.enforceUniquePeople;
}
// Enforce unique names always
state.enforceUniquePeople = true;

function populateMergeSelects() {
    /* merge feature removed */
}

let stationModal = null;
let stationNameInput = null;
let stationStyleSelect = null;
let stationAddToMatrixCheckbox = null;
let stationModalSaveBtn = null;
let stationModalDeleteBtn = null;
let stationIconInput = null;
let stationIconSelect = null;
let stationShiftList = null;
let availableIcons = [];
const DEFAULT_ICONS = ["assembly.png", "electroetch.png", "laser.png", "qualitycontrol.png"];
const ICON_BASE = "icons/";
let availableAvatars = [];
let editingStationId = null;
const BASE_SHIFTS = Array.from({ length: 24 }, (_, h) => {
    const label = `${String(h).padStart(2, "0")}:00`;
    return { id: `shift-${label}`, label, time: label };
});
// personPickerEl declared above
// personPickerCleanup declared above
const appTitleEl = document.querySelector(".topbar .title");
const savedTitle = (localStorage.getItem("appTitle") || "").trim();
if (appTitleEl && savedTitle) appTitleEl.textContent = savedTitle;
let personModal = null;
let personNameInput = null;
let personAvatarSelect = null;
let personModalSaveBtn = null;
let personModalDeleteBtn = null;
let editingPersonName = null;
let dateModal = null;
let dateInputEl = null;
let suggestionsModal = null;
let worklogModal = null;

function ensureSuggestionsModal() {
    if (suggestionsModal) return;
    suggestionsModal = document.createElement("div");
    suggestionsModal.id = "suggestionsModal";
    suggestionsModal.className = "modal hidden";
    suggestionsModal.innerHTML = `
    <div class="modal-backdrop"></div>
    <div class="modal-card" role="dialog" aria-modal="true" aria-labelledby="suggestionsTitle">
      <div class="modal-header">
        <div class="modal-title" id="suggestionsTitle">Suggestions</div>
        <button type="button" class="modal-close" aria-label="Close">×</button>
      </div>
      <div class="modal-body">
        <p>Share quick ideas to improve the planner. This is a simple notes space; copy them where you track feedback.</p>
        <textarea id="suggestionsNote" class="inp" rows="6" style="width:100%;resize:vertical;" placeholder="Jot your suggestion here..."></textarea>
      </div>
      <div class="modal-footer">
        <div style="display:flex;justify-content:flex-end;width:100%;gap:8px;">
          <button type="button" class="primary" id="btnCloseSuggestions">Close</button>
        </div>
      </div>
    </div>
  `;
    document.body.appendChild(suggestionsModal);
    const closeBtn = suggestionsModal.querySelector(".modal-close");
    const backdrop = suggestionsModal.querySelector(".modal-backdrop");
    const closeFooterBtn = suggestionsModal.querySelector("#btnCloseSuggestions");
    const hide = () => suggestionsModal.classList.add("hidden");
    closeBtn?.addEventListener("click", hide);
    backdrop?.addEventListener("click", hide);
    closeFooterBtn?.addEventListener("click", hide);
    suggestionsModal.addEventListener("keydown", (e) => {
        if (e.key === "Escape") hide();
    });
}

function openSuggestionsModal() {
    ensureSuggestionsModal();
    suggestionsModal.classList.remove("hidden");
    const textarea = suggestionsModal.querySelector("#suggestionsNote");
    textarea?.focus();
}

function ensureWorklogModal() {
    if (worklogModal) return;
    worklogModal = document.createElement("div");
    worklogModal.id = "worklogModal";
    worklogModal.className = "modal hidden";
    worklogModal.innerHTML = `
    <div class="modal-backdrop"></div>
    <div class="modal-card" role="dialog" aria-modal="true" aria-labelledby="worklogTitle">
      <div class="modal-header">
        <div class="modal-title" id="worklogTitle">Worklog</div>
        <button type="button" class="modal-close" aria-label="Close">×</button>
      </div>
      <div class="modal-body" style="max-height:60vh;overflow:auto;">
        <div id="worklogTable" tabindex="-1"></div>
      </div>
      <div class="modal-footer">
        <div style="display:flex;justify-content:flex-end;width:100%;">
          <button type="button" class="primary" id="btnCloseWorklog">Close</button>
        </div>
      </div>
    </div>
  `;
    document.body.appendChild(worklogModal);
    const closeBtn = worklogModal.querySelector(".modal-close");
    const backdrop = worklogModal.querySelector(".modal-backdrop");
    const closeFooterBtn = worklogModal.querySelector("#btnCloseWorklog");
    const hide = () => worklogModal.classList.add("hidden");
    closeBtn?.addEventListener("click", hide);
    backdrop?.addEventListener("click", hide);
    closeFooterBtn?.addEventListener("click", hide);
    worklogModal.addEventListener("keydown", (e) => {
        if (e.key === "Escape") hide();
    });
}

function openWorklogModal() {
    ensureWorklogModal();
    renderWorkLog();
    worklogModal.classList.remove("hidden");
    worklogModal.querySelector("#worklogTable")?.focus?.();
}

function ensureStationModal() {
    if (stationModal) return;
    stationModal = document.createElement("div");
    stationModal.id = "stationModal";
    stationModal.className = "modal hidden";
    stationModal.innerHTML = `
    <div class="modal-backdrop"></div>
    <div class="modal-card">
      <div class="modal-header">
        <div class="modal-title">Add station</div>
        <button type="button" class="modal-close" aria-label="Close">×</button>
      </div>
      <div class="modal-body">
        <div class="row mb10">
          <input id="stationName" class="inp" style="flex:1;" placeholder="Station name..." />
          <input id="stationStyle" type="color" class="inp w80" value="#7f7f7f" title="Pick station color" />
        </div>
        <div class="row mb10">
          <select id="stationIconSelect" class="inp" style="flex:1;min-width:160px;">
            <option value="">(No icon)</option>
          </select>
        </div>
        <div class="row mb10">
          <input id="stationIcon" class="inp" style="flex:1;" placeholder="Icon (emoji or short label, optional)" />
        </div>
        <div class="row mb10 station-shifts-picker">
          <div class="muted" style="min-width:120px;">Shifts:</div>
          <div id="stationShiftList" style="display:flex;flex-wrap:wrap;gap:6px;"></div>
        </div>
        <div class="row mb10">
          <label class="muted"><input id="stationAddToMatrix" type="checkbox" /> Add to skill matrix</label>
        </div>
      </div>
      <div class="modal-footer">
        <div style="display:flex;gap:8px;justify-content:flex-end;width:100%;">
          <button type="button" id="btnDeleteStation" class="danger admin-only" style="display:none;">Remove</button>
          <button type="button" id="btnAddStation" class="primary">Save station</button>
        </div>
      </div>
    </div>
  `;
    document.body.appendChild(stationModal);

    stationNameInput = stationModal.querySelector("#stationName");
    stationStyleSelect = stationModal.querySelector("#stationStyle");
    stationIconInput = stationModal.querySelector("#stationIcon");
    stationIconSelect = stationModal.querySelector("#stationIconSelect");
    stationShiftList = stationModal.querySelector("#stationShiftList");
    stationAddToMatrixCheckbox = stationModal.querySelector("#stationAddToMatrix");
    stationModalSaveBtn = stationModal.querySelector("#btnAddStation");
    stationModalDeleteBtn = stationModal.querySelector("#btnDeleteStation");
    const closeBtn = stationModal.querySelector(".modal-close");
    const backdrop = stationModal.querySelector(".modal-backdrop");

    const hide = () => stationModal.classList.add("hidden");
    closeBtn?.addEventListener("click", hide);
    backdrop?.addEventListener("click", hide);
    stationModal.addEventListener("keydown", (e) => {
        if (e.key === "Escape") hide();
        if (e.key === "Enter" && e.target === stationNameInput) {
            e.preventDefault();
            handleAddStation();
        }
    });
    stationModalSaveBtn?.addEventListener("click", handleAddStation);
    stationModalDeleteBtn?.addEventListener("click", () => {
        if (confirm("Remove this station?")) removeCurrentStation();
    });
}

function openStationModal(stationId = null) {
    ensureStationModal();
    editingStationId = stationId;
    const st = stationId ? state.stations.find(s => s.id === stationId) : null;
    stationNameInput.value = st?.label || "";
    stationStyleSelect.value = st?.style || "#7f7f7f";
    if (stationIconInput) stationIconInput.value = st?.icon || "";
    if (stationIconSelect) stationIconSelect.value = st?.icon || "";
    stationAddToMatrixCheckbox.checked = stationId ? state.matrixStations?.includes(st?.matrixName) : true;
    stationModal.classList.remove("hidden");
    stationNameInput.focus();
    populateIconSelect();
    populateShiftCheckboxes(st?.shifts);
    if (stationModalDeleteBtn) {
        stationModalDeleteBtn.style.display = (stationId && isAdminBarVisible()) ? "inline-block" : "none";
    }
}

function handleAddStation() {
    const name = (stationNameInput?.value || "").trim();
    if (!name) return;
    const style = stationStyleSelect?.value || "";
    const icon = (stationIconSelect?.value || stationIconInput?.value || "").trim();
    const shifts = getSelectedShiftIds();
    if (editingStationId) {
        const st = state.stations.find(s => s.id === editingStationId);
        if (!st) return;
        st.label = name;
        st.style = style;
        st.icon = icon;
        st.shifts = shifts;
    } else {
        const id = "station-" + slugify(name);
        if (state.stations.some(s => s.id === id || s.label.toLowerCase() === name.toLowerCase())) {
            stationNameInput.value = "";
            return;
        }
        state.stations.push({ id, label: name, style, matrixName: name, icon, shifts });
    }
    const addToMatrix = stationAddToMatrixCheckbox?.checked;
    if (addToMatrix) {
        if (!Array.isArray(state.matrixStations)) state.matrixStations = [];
        if (!state.matrixStations.some(m => m.toLowerCase() === name.toLowerCase())) {
            state.matrixStations.push(name);
        }
    }
    ensureShape();
    save();
    renderAll();
    stationNameInput.value = "";
    if (stationIconInput) stationIconInput.value = "";
    if (stationIconSelect) stationIconSelect.value = "";
    if (stationAddToMatrixCheckbox) stationAddToMatrixCheckbox.checked = false;
    editingStationId = null;
    stationModal?.classList.add("hidden");
}

function removeCurrentStation() {
    if (!editingStationId) return;
    const idx = state.stations.findIndex(s => s.id === editingStationId);
    if (idx >= 0) removeStationByIndex(idx);
    editingStationId = null;
    stationModal?.classList.add("hidden");
}

const btnAddShift = document.getElementById("btnAddShift");
const shiftLabelInput = document.getElementById("shiftLabel");
if (btnAddShift && shiftLabelInput) {
    btnAddShift.classList.add("admin-only");
    btnAddShift.addEventListener("click", () => {
        const label = (shiftLabelInput.value || "").trim();
        if (!label) return;
        const time = label;
        const id = "shift-" + slugify(time);
        if (state.shifts.some(sh => sh.id === id || sh.label.toLowerCase() === label.toLowerCase())) {
            shiftLabelInput.value = "";
            return;
        }
        state.shifts.push({ id, label, time });
        state.shifts.sort((a, b) => (a.time || a.label || "").localeCompare(b.time || b.label || ""));
        ensureShape();
        save();
        renderAll();
        shiftLabelInput.value = "";
    });
}

const adminIdleInput = document.getElementById("adminIdleMinutes");
if (adminIdleInput) {
    adminIdleInput.value = state.adminIdleMinutes ?? 10;
    adminIdleInput.addEventListener("change", () => {
        const val = Number(adminIdleInput.value || 10);
        state.adminIdleMinutes = Number.isFinite(val) && val > 0 ? val : 10;
        save();
    });
}

const adminPwdInput = document.getElementById("adminNewPassword");
const btnSetAdminPassword = document.getElementById("btnSetAdminPassword");
if (btnSetAdminPassword && adminPwdInput) {
    btnSetAdminPassword.addEventListener("click", () => {
        const pwd = (adminPwdInput.value || "").trim();
        if (!pwd) {
            alert("Password cannot be empty.");
            return;
        }
        state.adminPassword = pwd;
        adminPwdInput.value = "";
        save();
        alert("Admin password updated.");
    });
}

// Kick off initial render now that all DOM refs are wired
setInterval(renderAll, 60000); // refresh every minute to apply time-based locks

/* =========================
   Tabs
========================= */
function showTab(name) {
    document.getElementById("tab-planning")?.classList.toggle("hidden", name !== "planning");
    renderAll();
}

function ensureAdminAccess() {
    if (isAdminUnlocked) return true;
    const pwd = prompt("Enter admin password");
    if (pwd === state.adminPassword) {
        isAdminUnlocked = true;
        return true;
    }
    alert("Incorrect password");
    return false;
}

/* =========================
   Save workflow (NO locking)
========================= */
function dayIndexForISO(iso, weekStartISO) {
    const diff = daysBetweenISO(weekStartISO, iso);
    return (diff >= 0 && diff < state.days.length) ? diff : -1;
}

function saveWeekToWorkLog() {
    const weekDates = state.days.map((_, d) => addDaysISO(state.weekStartISO, d));

    // Remove existing entries for this week to avoid duplicates
    state.workLog = state.workLog.filter(r => !weekDates.includes(r.dateISO));

    // Add current assignments for whole week
    let count = 0;
    for (let s = 0; s < state.stations.length; s++) {
        for (let h = 0; h < state.shifts.length; h++) {
            for (let d = 0; d < state.days.length; d++) {
                const cell = state.assignments[s][h][d];
                const person = Array.isArray(cell) ? cell : [cell];
                if (!person || person === "------") continue;

                state.workLog.push({
                    dateISO: addDaysISO(state.weekStartISO, d),
                    stationId: state.stations[s].id,
                    shiftId: state.shifts[h].id,
                    person
                });
                count++;
            }
        }
    }

    // keep draft in sync
    state.weekDrafts[state.weekStartISO] = state.assignments;

    pushBackup("Save Week");
    save();      // explicit commit
    renderAll(); // update matrix + worklog

    alert(count === 0
        ? "Saved week (no assignments were logged)."
        : `Saved week. Logged ${count} assignments.`);
}

/* =========================
   Persistence (NO autosave)
========================= */
async function save() {
    syncWorkLogFromDrafts();
    trimWeekDrafts(MAX_WEEK_DRAFTS);
    const serialized = JSON.stringify(state);
    snapshotBackup(serialized);
    cacheBackups();

    try {
        const resp = await fetch(API_BASE + "/state", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: serialized
        });
        if (!resp.ok) throw new Error("HTTP " + resp.status);
        const data = await resp.json().catch(() => ({}));
        if (!data.ok) throw new Error(data.error || "Save failed");
        isDirty = false;
        setStatus("Saved (server)");
        return;
    } catch (err) {
        console.warn("Server save failed, falling back to localStorage", err);
    }

    try {
        localStorage.setItem(KEY, serialized);
        isDirty = false;
        setStatus("Saved (local)");
    } catch (err) {
        console.error("Save failed", err);
        setStatus("Save failed");
        alert("Save failed. Storage may be full. Try clearing old weeks.\n\nDetails: " + (err?.message || err));
    }
}

async function load() {
    // 1) try server
    try {
        const resp = await fetch(API_BASE + "/state");
        if (!resp.ok) throw INSTALL_NEEDED;
        const parsed = await resp.json();
        return validateStateOrThrow({ ...defaultState(), ...parsed });
    } catch {
        // fall through to local options
    }

    // 2) try primary localStorage state
    try {
        const raw = localStorage.getItem(KEY);
        if (raw) {
            const parsed = JSON.parse(raw);
            return validateStateOrThrow({ ...defaultState(), ...parsed });
        }
    } catch {
        // ignore
    }

    // 3) try new rolling backups
    const latestBackup = getLatestBackupEntry();
    if (latestBackup) return latestBackup;

    // 4) try legacy snapshot backups
    const legacy = loadLatestBackup();
    if (legacy) return legacy;

    throw INSTALL_NEEDED;
}

function loadBackups() {
    try {
        const raw = localStorage.getItem(BACKUP_KEY);
        const parsed = raw ? JSON.parse(raw) : [];
        if (!Array.isArray(parsed)) return [];
        return parsed.filter(b => typeof b?.ts === "string" && typeof b?.data === "string");
    } catch {
        return [];
    }
}

function cacheBackups() {
    try {
        localStorage.setItem(BACKUP_KEY, JSON.stringify(backups));
    } catch {
        // ignore quota errors
    }
}

let backups = loadBackups();

function pushBackup(reason = "Auto") {
    const entry = { ts: new Date().toISOString(), reason, data: JSON.stringify(state) };
    backups.push(entry);
    if (backups.length > MAX_BACKUPS) {
        backups = backups.slice(-MAX_BACKUPS);
    }
    cacheBackups();
    sendBackupToServer(entry);
}

function restoreBackup(ts) {
    const entry = backups.find(b => b.ts === ts);
    if (!entry) return null;
    try {
        const parsed = JSON.parse(entry.data);
        return validateStateOrThrow({ ...defaultState(), ...parsed });
    } catch {
        return null;
    }
}

function renderBackups() {
    const sel = document.getElementById("backupSelect");
    if (!sel) return;
    while (sel.firstChild) sel.removeChild(sel.firstChild);
    const latest = backups.slice().reverse();
    latest.forEach(b => {
        const opt = document.createElement("option");
        const label = new Date(b.ts).toLocaleString() + (b.reason ? ` – ${b.reason}` : "");
        opt.value = b.ts;
        opt.textContent = label;
        sel.appendChild(opt);
    });
}

function getLatestBackupEntry() {
    const latest = loadBackups().slice().reverse().find(b => b?.data);
    if (!latest) return null;
    try {
        const parsed = JSON.parse(latest.data);
        return validateStateOrThrow({ ...defaultState(), ...parsed });
    } catch {
        return null;
    }
}

async function sendBackupToServer(entry) {
    try {
        await fetch(API_BASE + "/backup", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify(entry)
        });
    } catch {
        // best-effort; ignore if offline
    }
}

function showInstallPage() {
    document.body.innerHTML = `
  <div style="max-width:720px;margin:50px auto;font-family:Verdana,Segoe UI,Arial,sans-serif;color:#e6eefc;background:#0b1220;border:1px solid #223044;border-radius:14px;padding:24px;box-shadow:0 12px 34px rgba(0,0,0,.45);">
    <h2 style="margin-top:0;">Welcome to the Planning App Setup</h2>
    <p>Add People, stations and shifts:</p>

    <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:14px;">
      <div style="border:1px solid #223044;border-radius:10px;padding:10px;">
        <h4 style="margin:6px 0;">People</h4>
        <div style="display:flex;gap:8px;align-items:center;margin-bottom:8px;">
          <input id="installPersonInput" class="inp" style="padding:6px 8px;" placeholder="Add person..." />
          <button id="btnInstallAddPerson" style="padding:6px 10px;border-radius:8px;border:1px solid #446bff;background:#1e2d4f;color:#fff;cursor:pointer;">Add</button>
        </div>
        <ul id="installPeopleList" style="list-style:none;padding-left:0;margin:0;max-height:160px;overflow:auto;border:1px solid #223044;border-radius:8px;">
        </ul>
      </div>

      <div style="border:1px solid #223044;border-radius:10px;padding:10px;">
        <h4 style="margin:6px 0;">Stations</h4>
        <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;margin-bottom:8px;">
          <input id="installStationName" class="inp" style="flex:1;min-width:120px;padding:6px 8px;" placeholder="Station name..." />
          <input id="installStationColor" type="color" value="#7f7f7f" style="width:46px;height:36px;border:1px solid #223044;border-radius:6px; padding:0;" />
          <button id="btnInstallAddStation" style="padding:6px 10px;border-radius:8px;border:1px solid #446bff;background:#1e2d4f;color:#fff;cursor:pointer;">Add</button>
        </div>
        <ul id="installStationsList" style="list-style:none;padding-left:0;margin:0;max-height:160px;overflow:auto;border:1px solid #223044;border-radius:8px;"></ul>
      </div>

      <div style="border:1px solid #223044;border-radius:10px;padding:10px;">
        <h4 style="margin:6px 0;">Shifts</h4>
        <div style="display:flex;gap:8px;align-items:center;margin-bottom:8px;">
          <input id="installShiftInput" class="inp" style="padding:6px 8px;" placeholder="08:00" />
          <button id="btnInstallAddShift" style="padding:6px 10px;border-radius:8px;border:1px solid #446bff;background:#1e2d4f;color:#fff;cursor:pointer;">Add</button>
        </div>
        <ul id="installShiftsList" style="list-style:none;padding-left:0;margin:0;max-height:160px;overflow:auto;border:1px solid #223044;border-radius:8px;"></ul>
      </div>
    </div>

    <button id="btnInitData" style="margin-top:16px;padding:10px 14px;border-radius:10px;border:1px solid #446bff;background:#1e2d4f;color:#fff;cursor:pointer;">Install</button>
    <div id="installStatus" style="margin-top:10px;color:#9bb0c9;"></div>
  </div>`;

    const btn = document.getElementById("btnInitData");
    const statusEl = document.getElementById("installStatus");
    const peopleListEl = document.getElementById("installPeopleList");
    const stationListEl = document.getElementById("installStationsList");
    const shiftListEl = document.getElementById("installShiftsList");
    const personInput = document.getElementById("installPersonInput");
    const stationNameInput = document.getElementById("installStationName");
    const stationColorInput = document.getElementById("installStationColor");
    const shiftInput = document.getElementById("installShiftInput");

    const people = [];
    const stations = [];
    const shifts = [];

    function renderInstallLists() {
        if (peopleListEl) {
            peopleListEl.innerHTML = people.map(p => `<li style="padding:6px 8px;border-bottom:1px solid #223044;">${p}</li>`).join("");
        }
        if (stationListEl) {
            stationListEl.innerHTML = stations.map(s => `
        <li style="padding:6px 8px;border-bottom:1px solid #223044;display:flex;align-items:center;gap:8px;">
          <span style="display:inline-block;width:14px;height:14px;border:1px solid #223044;border-radius:3px;background:${s.style};"></span>
          <span>${s.label}</span>
        </li>`).join("");
        }
        if (shiftListEl) {
            shiftListEl.innerHTML = shifts.map(sh => `<li style="padding:6px 8px;border-bottom:1px solid #223044;">${sh.label}</li>`).join("");
        }
    }

    document.getElementById("btnInstallAddPerson")?.addEventListener("click", () => {
        const val = toTitleCase((personInput?.value || "").trim());
        if (!val) return;
        people.push(val);
        if (personInput) personInput.value = "";
        renderInstallLists();
    });

    document.getElementById("btnInstallAddStation")?.addEventListener("click", () => {
        const name = toTitleCase((stationNameInput?.value || "").trim());
        if (!name) return;
        const color = (stationColorInput?.value || "#7f7f7f").trim();
        stations.push({ id: "station-" + slugify(name), label: name, style: color, matrixName: name });
        if (stationNameInput) stationNameInput.value = "";
        renderInstallLists();
    });

    document.getElementById("btnInstallAddShift")?.addEventListener("click", () => {
        const label = (shiftInput?.value || "").trim();
        if (!label) return;
        shifts.push({ id: "shift-" + slugify(label), label, time: label });
        if (shiftInput) shiftInput.value = "";
        renderInstallLists();
    });

    if (btn) {
        btn.onclick = async () => {
            statusEl.textContent = "Creating...";
            try {
                state = {
                    weekStartISO: isoWeekStart(isoToday()),
                    defaultWeekMode: "current",
                    defaultWeekFixedISO: isoWeekStart(isoToday()),
                    lockHour: -1,
                    lockGraceMinutes: 0,
                    lockDays: [],
                    days: ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday"],
                    shifts,
                    stations,
                    matrixStations: stations.map(s => s.matrixName),
                    people: ["------"].concat(people),
                    peopleCaseMode: "none",
                    enforceUniquePeople: true,
                    assignments: [],
                    workLog: [],
                    weekDrafts: {},
                    heatThresholds: { green: 2, amber: 3 },
                    adminPassword: "admin",
                    adminIdleMinutes: 10
                };

                ensureShape();
                await save();
                statusEl.textContent = "Created. Reloading...";
                location.reload();
            } catch (err) {
                console.error(err);
                statusEl.textContent = "Failed: " + (err?.message || err);
            }
        };
    }
}

function splitLines(text) {
    return String(text || "")
        .split(/\r?\n/)
        .map(s => s.trim())
        .filter(Boolean);
}

function loadLatestBackup() {
    try {
        const raw = localStorage.getItem(KEY + "_backups");
        if (!raw) return null;
        const backups = JSON.parse(raw);
        for (const entry of backups) {
            const payload = entry?.data ?? entry?.state;
            if (!payload) continue;
            try {
                const obj = typeof payload === "string" ? JSON.parse(payload) : payload;
                const merged = validateStateOrThrow({ ...defaultState(), ...obj });
                merged.__ts = entry?.ts || Date.now();
                return merged;
            } catch {
                continue;
            }
        }
        return null;
    } catch {
        return null;
    }
}

/* =========================
   Shape normalization
========================= */
function ensureShape() {
    // Single selected day; keep date normalized
    state.weekStartISO = (state.weekStartISO || isoToday()).slice(0, 10);
    state.days = ["Day"];
    // lock settings removed; always unlocked
    state.lockHour = -1;
    state.lockGraceMinutes = 0;
    state.lockDays = [];

    state.stations = normalizeStations(state.stations || []);
    if (!Array.isArray(state.shifts) || state.shifts.length === 0) {
        state.shifts = BASE_SHIFTS.slice();
    } else {
        state.shifts = normalizeShifts(state.shifts || []);
    }

    // Normalize people (keep placeholder at index 0)
    if (!Array.isArray(state.people)) state.people = ["------"];
    state.people = state.people
        .map(p => (typeof p === "string" ? p.trim() : ""))
        .map(p => p.replace(/\s+/g, " "))
        .filter((p, i) => (i === 0 ? true : p !== ""));
    if (state.people.length === 0) state.people = ["------"];
    if (state.people[0] !== "------") state.people.unshift("------");

    const S = state.stations.length;
    const H = state.shifts.length;
    const D = state.days.length;

    if (!Array.isArray(state.matrixStations) || state.matrixStations.length === 0) {
        state.matrixStations = [];
    }
    state.matrixStations = Array.from(new Set(state.matrixStations.map(m => (m || "").trim()).filter(Boolean)));
    if (!state.heatThresholds) state.heatThresholds = { green: 2, amber: 3 };
    state.heatThresholds.green = Number.isFinite(state.heatThresholds.green) ? state.heatThresholds.green : 2;
    state.heatThresholds.amber = Number.isFinite(state.heatThresholds.amber) ? state.heatThresholds.amber : 3;
    if (!state.peopleCaseMode) state.peopleCaseMode = "none";
    state.enforceUniquePeople = !!state.enforceUniquePeople;
    if (!state.defaultWeekMode) state.defaultWeekMode = "current";
    if (!state.defaultWeekFixedISO) state.defaultWeekFixedISO = isoToday();
    if (!state.adminPassword) state.adminPassword = "admin";
    if (!Number.isFinite(state.adminIdleMinutes)) state.adminIdleMinutes = 10;

    // assignments
    state.assignments = normalizeAssignments(state.assignments, S, H, D);

    // groups
    state.groups = normalizeGroups(state.groups || [], state.stations);

    // week drafts
    if (typeof state.weekDrafts !== "object" || state.weekDrafts === null) state.weekDrafts = {};

    // workLog
    if (!Array.isArray(state.workLog)) state.workLog = [];
    state.workLog = migrateWorkLog(state.workLog, state.stations, state.shifts);
}

/* =========================
   Rendering
========================= */
function renderAll() {
    try {
        const weekEl = document.getElementById("weekStart");
        if (weekEl) weekEl.value = isoToWeekInput(state.weekStartISO);
        const dayEl = document.getElementById("currentDay");
        if (dayEl) dayEl.innerHTML = `<div>${dayNameFromISO(state.weekStartISO)}</div><div class="muted" style="font-size:12px;">${prettyDate(state.weekStartISO)}</div>`;
        renderPlanningTable();
        renderMatrix();
        renderPeople();
        renderWorkLog();
        renderStations();
        renderGroups();
        renderShifts();
        renderAbsent();
        syncSheetHeight();
        syncPeopleUI();
        if (!availableAvatars.length && !avatarListPromise) {
            avatarListPromise = loadAvatarList().finally(() => {
                avatarListPromise = null;
                renderPeople();
                renderStations();
                renderAbsent();
            });
        }
    } catch (err) {
        console.error("renderAll failed", err);
    }
}

function loadWeekAssignments(weekStartISO) {
    const S = state.stations.length;
    const H = state.shifts.length;
    const D = state.days.length;
    const cached = state.weekDrafts?.[weekStartISO];
    try {
        if (cached) return normalizeAssignments(cached, S, H, D);
        return assignmentsFromWorkLog(weekStartISO);
    } catch {
        return normalizeAssignments([], S, H, D);
    }
}

function normalizeAssignments(assignments, S, H, D) {
    const out = [];
    for (let s = 0; s < S; s++) {
        out[s] = [];
        for (let h = 0; h < H; h++) {
            out[s][h] = [];
            for (let d = 0; d < D; d++) {
                const val = assignments?.[s]?.[h]?.[d];
                if (Array.isArray(val)) {
                    out[s][h][d] = val.filter(p => typeof p === "string" && p && p !== "------").slice(0, 2);
                } else if (typeof val === "string" && val && val !== "------") {
                    out[s][h][d] = [val];
                } else {
                    out[s][h][d] = [];
                }
            }
        }
    }
    return out;
}

function assignmentsAllBlank(assignments) {
    for (const station of assignments || []) {
        for (const shift of station || []) {
            for (const person of shift || []) {
                const persons = Array.isArray(person) ? person : [person];
                if (persons.some(p => p && p !== "------")) return false;
            }
        }
    }
    return true;
}

function assignmentsFromWorkLog(weekStartISO) {
    const S = state.stations.length;
    const H = state.shifts.length;
    const D = state.days.length;
    const grid = normalizeAssignments([], S, H, D);
    const weekDates = state.days.map((_, d) => addDaysISO(weekStartISO, d));

    for (const r of state.workLog) {
        const dayIdx = weekDates.indexOf(r.dateISO);
        if (dayIdx === -1) continue;
        const sIdx = state.stations.findIndex(st => st.id === r.stationId);
        if (sIdx === -1) continue;
        const hIdx = state.shifts.findIndex(sh => sh.id === r.shiftId);
        if (hIdx === -1) continue;
        const cell = grid[sIdx][hIdx][dayIdx] || [];
        if (!cell.includes(r.person)) cell.push(r.person);
        grid[sIdx][hIdx][dayIdx] = cell.slice(0, 2);
    }

    return grid;
}

function migrateWorkLog(workLog, stations, shifts) {
    const stationByLabel = new Map(stations.map(s => [s.label, s.id]));
    const stationByMatrix = new Map(stations.map(s => [s.matrixName, s.id]));
    const shiftByLabel = new Map(shifts.map(s => [s.label, s.id]));

    return (workLog || []).map(r => {
        const stationId = r.stationId
            || stationByLabel.get(r.station)
            || stationByMatrix.get(r.station)
            || r.stationId;
        const shiftId = r.shiftId || shiftByLabel.get(r.shift) || r.shiftId;
        return {
            dateISO: r.dateISO,
            stationId,
            shiftId,
            person: r.person || ""
        };
    }).filter(r => !!r.dateISO && !!r.stationId && !!r.shiftId && !!r.person);
}

function buildPeopleOptions(grid) {
    const set = new Set(state.people || []);
    for (const station of grid || []) {
        for (const shift of station || []) {
            for (const person of shift || []) {
                if (!person || person === "------") continue;
                if (!set.has(person)) set.add(person); // keep removed/historic names visible
            }
        }
    }
    return Array.from(set);
}

function handleTitleEdit() {
    const text = (appTitleEl?.textContent || "").trim();
    if (text) localStorage.setItem("appTitle", text);
}

function handleTitleBlur() {
    const saved = (localStorage.getItem("appTitle") || "").trim();
    if (saved && appTitleEl) appTitleEl.textContent = saved;
}

function normalizeStations(stations) {
    return (stations || []).map((st, i) => ({
        id: st?.id || `station-${i}`,
        label: st?.label || `Station ${i + 1}`,
        style: st?.style || "",
        matrixName: st?.matrixName || st?.label || `Station ${i + 1}`,
        icon: st?.icon || "",
        shifts: Array.isArray(st?.shifts)
            ? st.shifts.filter(id => typeof id === "string" && id).map(id => id.trim())
            : []
    }));
}

function normalizeShifts(shifts) {
    return (shifts || []).map((sh, i) => ({
        id: sh?.id || `shift-${i}`,
        label: sh?.label || sh?.time || `Shift ${i + 1}`,
        time: sh?.time || sh?.label || ""
    }));
}

function normalizeGroups(groups, stations) {
    const stationIds = new Set((stations || []).map(s => s.id));
    return (groups || [])
        .map((g, i) => ({
            id: g?.id || `group-${i}`,
            label: (g?.label || "").trim() || `Group ${i + 1}`,
            stationIds: Array.from(new Set((g?.stationIds || []).filter(id => stationIds.has(id))))
        }))
        .filter(g => !!g.label);
}

function renderPlanningTable() {
    const host = document.getElementById("planningTable");
    if (!host) return;

    const D = state.days.length;
    const grid = state.assignments || [];
    const optionPeople = buildPeopleOptions(grid);
    const todayISO = isoToday();
    const lockedDayIndex = -1;
    const isLockedNow = false;

    const t = document.createElement("table");
    const thead = document.createElement("thead");
    const hr = document.createElement("tr");

    const thA = document.createElement("th");
    thA.className = "w-station";
    thA.textContent = "Station/Day";
    hr.appendChild(thA);

    const thB = document.createElement("th");
    thB.className = "w-shift";
    thB.textContent = "Shift";
    hr.appendChild(thB);

    for (let d = 0; d < D; d++) {
        const th = document.createElement("th");
        th.className = "w-day";
        th.textContent = state.days[d];
        hr.appendChild(th);
    }

    thead.appendChild(hr);
    t.appendChild(thead);

    const tbody = document.createElement("tbody");

    for (let s = 0; s < state.stations.length; s++) {
        const shiftIds = (state.stations[s].shifts && state.stations[s].shifts.length)
            ? state.stations[s].shifts
            : state.shifts.map(sh => sh.id);
        for (let hIdx = 0; hIdx < shiftIds.length; hIdx++) {
            const shId = shiftIds[hIdx];
            const h = state.shifts.findIndex(x => x.id === shId);
            if (h === -1) continue;
            const tr = document.createElement("tr");

            const tdStation = document.createElement("td");
            const st = state.stations[s];
            applyStationColor(tdStation, st);
            tdStation.textContent = h === 0 ? st.label : "";
            tr.appendChild(tdStation);

            const tdShift = document.createElement("td");
            tdShift.className = "center";
            applyStationColor(tdShift, st);
            tdShift.textContent = state.shifts[h].label;
            tr.appendChild(tdShift);

            for (let d = 0; d < D; d++) {
                const td = document.createElement("td");
                applyStationColor(td, st, true);
                const sel = document.createElement("select");

                for (const p of optionPeople) {
                    const opt = document.createElement("option");
                    opt.value = p;
                    opt.textContent = (p === "------") ? "" : p; // show empty
                    sel.appendChild(opt);
                }

                {
                    const cell = grid[s]?.[h]?.[d];
                    sel.value = Array.isArray(cell) ? (cell[0] || "------") : (cell || "------");
                }

                if (st?.style?.startsWith("#")) {
                    sel.style.backgroundColor = st.style;
                    sel.style.color = "#0b0f14";
                } else if (st?.style) {
                    sel.classList.add(st.style);
                }

                sel.addEventListener("change", () => {
          state.assignments[s][h][d] = sel.value === "------" ? [] : [sel.value];
                    state.weekDrafts[state.weekStartISO] = state.assignments;
                    dirty();
                });

                td.appendChild(sel);
                tr.appendChild(td);
            }

            tbody.appendChild(tr);
        }
    }

    t.appendChild(tbody);

    host.innerHTML = "";
    host.appendChild(t);
}

function renderMatrix() {
    const host = document.getElementById("matrixTable");
    if (!host) return;

    // Filter out placeholder/blank/whitespace
    const people = state.people
        .map(p => (typeof p === "string" ? p.trim() : ""))
        .filter(p => p !== "" && p !== "------");

    const t = document.createElement("table");

    const thead = document.createElement("thead");
    const hr = document.createElement("tr");

    const h0 = document.createElement("th");
    h0.className = "matrix-head";
    h0.textContent = "Person/Group";
    hr.appendChild(h0);

    // Use groups as matrix columns; fall back to stations if no groups
    const groups = Array.isArray(state.groups) && state.groups.length
        ? state.groups.map(g => ({ id: g.id, label: g.label, stationIds: g.stationIds || [] }))
        : state.stations.map(s => ({ id: s.id, label: s.label, stationIds: [s.id] }));

    for (const st of groups) {
        const th = document.createElement("th");
        th.className = "matrix-head";
        th.textContent = st.label || st.id;
        hr.appendChild(th);
    }

    thead.appendChild(hr);
    t.appendChild(thead);

    const tbody = document.createElement("tbody");

    for (const person of people) {
        const tr = document.createElement("tr");

        const tdName = document.createElement("td");
        tdName.className = "person-cell";
        tdName.textContent = person;
        tr.appendChild(tdName);

        for (const st of groups) {
            const td = document.createElement("td");
            td.className = "center";

            const lastISO = lastWorkedGrouped(person, st);
            td.classList.add(heatClassFromLastISO(lastISO));
            td.textContent = ""; // color only; no star marker
            td.title = "";
            td.style.cursor = "pointer";
            td.addEventListener("click", () => {
                openShiftMenu(td, person, st);
            });

            tr.appendChild(td);
        }

        tbody.appendChild(tr);
    }

    t.appendChild(tbody);

    host.innerHTML = "";
    host.appendChild(t);
}

function renderPeople() {
    const host = document.getElementById("peopleList");
    const adminHost = document.getElementById("peopleListAdmin");
    if (!host && !adminHost) return;

    if (host) host.innerHTML = "";
    if (adminHost) adminHost.innerHTML = "";

    // Build badges
    const badge = (label, value, opts = {}) => {
        const el = document.createElement("div");
        el.className = "person-badge" + (opts.muted ? " muted" : "");
        el.innerHTML = "";
        const avatar = createAvatarNode(value);
        const nameEl = document.createElement("div");
        nameEl.className = "person-name";
        nameEl.textContent = label;
        el.appendChild(avatar);
        el.appendChild(nameEl);
        el.draggable = true;
        el.dataset.person = value;
        el.addEventListener("dragstart", (e) => {
            e.dataTransfer?.setData("text/plain", value);
            e.dataTransfer?.setData("application/x-person", value);
            dragState.person = value;
            dragState.from = null;
        });
        return el;
    };

    for (const p of state.people.filter(p => p !== "------")) {
        const row = document.createElement("div");
        row.className = "item";

        row.appendChild(badge(p === "------" ? "(empty)" : p, p, { muted: false }));
        if (host) host.appendChild(row);
        if (adminHost) {
            const adminRow = document.createElement("div");
            adminRow.className = "item";
            const left = document.createElement("div");
            left.style.display = "flex";
            left.style.alignItems = "center";
            left.style.gap = "10px";
            left.appendChild(createAvatarNode(p));
            const nameLabel = document.createElement("div");
            nameLabel.textContent = p;
            left.appendChild(nameLabel);
            if (Array.isArray(state.absentPeople) && state.absentPeople.includes(p)) {
                const badge = document.createElement("span");
                badge.className = "pill pill-warn";
                badge.textContent = "Absent";
                left.appendChild(badge);
            }
            adminRow.appendChild(left);
            const right = document.createElement("div");
            const btn = document.createElement("button");
            btn.type = "button";
            btn.textContent = "Edit";
            btn.addEventListener("click", () => openPersonModal(p));
            right.appendChild(btn);
            adminRow.appendChild(right);
            adminHost.appendChild(adminRow);
        }
    }
}

function renderWorkLog() {
    const host = document.getElementById("worklogTable");
    if (!host) return;

    const t = document.createElement("table");

    const thead = document.createElement("thead");
    const hr = document.createElement("tr");
    ["Date", "Station", "Shift", "Person"].forEach(x => {
        const th = document.createElement("th");
        th.textContent = x;
        hr.appendChild(th);
    });
    thead.appendChild(hr);
    t.appendChild(thead);

    const tbody = document.createElement("tbody");
    const rows = [...state.workLog].sort((a, b) => (b.dateISO || "").localeCompare(a.dateISO || ""));
    for (const r of rows) {
        const tr = document.createElement("tr");
        const stationLabel = (state.stations.find(s => s.id === r.stationId)?.label) || r.stationId || "";
        const shiftLabel = (state.shifts.find(s => s.id === r.shiftId)?.label) || r.shiftId || "";
        tr.innerHTML = `
      <td class="center">${formatDateEU(r.dateISO)}</td>
      <td>${stationLabel}</td>
      <td class="center">${shiftLabel}</td>
      <td class="center">${r.person}</td>
    `;
        tbody.appendChild(tr);
    }

    t.appendChild(tbody);
    host.innerHTML = "";
    host.appendChild(t);
}

function syncWorkLogFromDrafts() {
    if (!state) return;

    const merged = new Map();
    for (const r of state.workLog || []) {
        if (!r?.dateISO || !r?.stationId || !r?.shiftId || !r?.person) continue;
        const key = `${r.dateISO}|${r.stationId}|${r.shiftId}`;
        merged.set(key, {
            dateISO: r.dateISO.slice(0, 10),
            stationId: r.stationId,
            shiftId: r.shiftId,
            person: r.person
        });
    }

    const weeks = (state.weekDrafts && typeof state.weekDrafts === "object")
        ? Object.entries(state.weekDrafts)
        : [];
    const S = state.stations.length;
    const H = state.shifts.length;
    const D = state.days.length;

    for (const [weekStartISO, draft] of weeks) {
        const grid = normalizeAssignments(draft, S, H, D);
        const weekDates = state.days.map((_, d) => addDaysISO(weekStartISO, d));

        for (let s = 0; s < S; s++) {
            const stationId = state.stations?.[s]?.id;
            if (!stationId) continue;
            for (let h = 0; h < H; h++) {
                const shiftId = state.shifts?.[h]?.id;
                if (!shiftId) continue;
                for (let d = 0; d < D; d++) {
                    const person = grid?.[s]?.[h]?.[d];
                    if (!person || person === "------") continue;
                    const dateISO = weekDates[d];
                    if (!dateISO) continue;
                    const key = `${dateISO}|${stationId}|${shiftId}`;
                    merged.set(key, { dateISO, stationId, shiftId, person });
                }
            }
        }
    }

    state.workLog = Array.from(merged.values());
}

function renderAbsent() {
    if (!absentSlot || !absentListEl) return;
    absentListEl.innerHTML = "";
    (state.absentPeople || []).forEach(name => {
        const row = document.createElement("div");
        row.className = "item";
        row.style.display = "flex";
        row.style.alignItems = "center";
        row.style.gap = "8px";
        row.appendChild(createAvatarNode(name));
        const label = document.createElement("div");
        label.textContent = name;
        row.appendChild(label);
        const btn = document.createElement("button");
        btn.type = "button";
        btn.textContent = "Remove";
        btn.addEventListener("click", () => {
            state.absentPeople = (state.absentPeople || []).filter(p => p !== name);
            save();
            renderAbsent();
            renderPeople();
            renderStations();
        });
        row.appendChild(btn);
        absentListEl.appendChild(row);
    });
}

function renderGroups() {
    const list = document.getElementById("groupList");
    if (!list) return;
    list.innerHTML = "";
    const groups = Array.isArray(state.groups) ? state.groups : [];
    const stations = state.stations || [];
    const stationMap = new Map(stations.map(s => [s.id, s]));

    if (!groups.length) {
        const empty = document.createElement("div");
        empty.className = "muted";
        empty.textContent = "No groups yet.";
        list.appendChild(empty);
        return;
    }

    groups.forEach(g => {
        const item = document.createElement("div");
        item.className = "item";
        item.style.flexDirection = "column";
        item.style.alignItems = "stretch";
        item.style.gap = "10px";
        item.draggable = true;
        item.addEventListener("dragstart", (e) => {
            dragState.groupFrom = groups.findIndex(x => x.id === g.id);
            e.dataTransfer?.setData("text/plain", g.id);
            item.classList.add("dragging");
        });
        item.addEventListener("dragend", () => {
            item.classList.remove("dragging");
            dragState.groupFrom = null;
        });
        item.addEventListener("dragover", (e) => {
            e.preventDefault();
            item.classList.add("drag-over");
        });
        item.addEventListener("dragleave", () => {
            item.classList.remove("drag-over");
        });
        item.addEventListener("drop", (e) => {
            e.preventDefault();
            item.classList.remove("drag-over");
            const fromIdx = dragState.groupFrom;
            const toIdx = groups.findIndex(x => x.id === g.id);
            reorderGroups(fromIdx, toIdx);
        });

        const head = document.createElement("div");
        head.style.display = "flex";
        head.style.alignItems = "center";
        head.style.gap = "10px";

        const title = document.createElement("div");
        title.style.fontWeight = "700";
        title.textContent = g.label || "Group";
        head.appendChild(title);

        const count = document.createElement("div");
        count.className = "pill";
        count.textContent = `${g.stationIds?.length || 0} stations`;
        head.appendChild(count);

        const del = document.createElement("button");
        del.type = "button";
        del.className = "danger";
        del.textContent = "Delete";
        del.style.marginLeft = "auto";
        del.addEventListener("click", () => {
            state.groups = (state.groups || []).filter(x => x.id !== g.id);
            save();
            renderGroups();
        });
        head.appendChild(del);
        item.appendChild(head);

        const chips = document.createElement("div");
        chips.className = "row";
        chips.style.flexWrap = "wrap";
        (g.stationIds || []).forEach(id => {
            const st = stationMap.get(id);
            const pill = document.createElement("div");
            pill.className = "pill";
            pill.textContent = st ? st.label : "(missing station)";
            const remove = document.createElement("button");
            remove.type = "button";
            remove.textContent = "Remove";
            remove.addEventListener("click", () => {
                g.stationIds = (g.stationIds || []).filter(sid => sid !== id);
                save();
                renderGroups();
            });
            const row = document.createElement("div");
            row.className = "row";
            row.appendChild(pill);
            row.appendChild(remove);
            chips.appendChild(row);
        });
        if (!(g.stationIds || []).length) {
            const muted = document.createElement("div");
            muted.className = "muted";
            muted.textContent = "No stations in this group.";
            chips.appendChild(muted);
        }
        item.appendChild(chips);

        const assignRow = document.createElement("div");
        assignRow.className = "row";
        assignRow.style.alignItems = "center";
        const select = document.createElement("select");
        select.className = "inp w180";
        const unused = stations.filter(s => !(g.stationIds || []).includes(s.id));
        if (!unused.length) {
            const opt = document.createElement("option");
            opt.value = "";
            opt.textContent = "All stations added";
            select.appendChild(opt);
            select.disabled = true;
        } else {
            const optBlank = document.createElement("option");
            optBlank.value = "";
            optBlank.textContent = "Add station…";
            select.appendChild(optBlank);
            unused.forEach(st => {
                const opt = document.createElement("option");
                opt.value = st.id;
                opt.textContent = st.label;
                select.appendChild(opt);
            });
        }
        assignRow.appendChild(select);
        const addBtn = document.createElement("button");
        addBtn.type = "button";
        addBtn.textContent = "Add";
        addBtn.disabled = select.disabled;
        addBtn.addEventListener("click", () => {
            const val = select.value;
            if (!val) return;
            if (!g.stationIds) g.stationIds = [];
            if (!g.stationIds.includes(val)) {
                g.stationIds.push(val);
                save();
                renderGroups();
            }
        });
        assignRow.appendChild(addBtn);
        item.appendChild(assignRow);

        list.appendChild(item);
    });
}

function renderStations() {
    const hosts = Array.from(document.querySelectorAll("[data-station-list]"));
    if (!hosts.length) return;
    closePersonPicker();
    closePersonPicker();

    // Precompute suggestion per empty slot: person with longest time since last worked (any station)
    const lastWorkedByPerson = new Map();
    const today = isoToday();
    const peoplePool = state.people.filter(p => p && p !== "------");
    // initialize as never worked
    for (const p of peoplePool) {
        lastWorkedByPerson.set(p, -Infinity);
    }
    for (const r of state.workLog || []) {
        if (!r.person || r.person === "------") continue;
        // later dates overwrite (keep most recent)
        lastWorkedByPerson.set(r.person, Date.parse(r.dateISO) || lastWorkedByPerson.get(r.person) || -Infinity);
    }
    // Also include current week's in-progress assignments so suggestions react immediately
    const weekDates = state.days.map((_, d) => addDaysISO(state.weekStartISO, d));
    for (let s = 0; s < state.assignments.length; s++) {
        const stationRow = state.assignments[s] || [];
        for (let h = 0; h < stationRow.length; h++) {
            const dayRow = stationRow[h] || [];
            for (let d = 0; d < dayRow.length; d++) {
                const person = dayRow[d];
                if (!person || person === "------") continue;
                const iso = weekDates[d] || today;
                const ts = Date.parse(iso) || -Infinity;
                const prev = lastWorkedByPerson.get(person) ?? -Infinity;
                if (ts > prev) lastWorkedByPerson.set(person, ts);
            }
        }
    }
    const suggestionSorted = peoplePool.slice().sort((a, b) => {
        const da = lastWorkedByPerson.get(a) ?? -Infinity;
        const db = lastWorkedByPerson.get(b) ?? -Infinity;
        if (da === db) return a.localeCompare(b);
        return da - db; // oldest (smallest timestamp / -Inf) first => longest idle first
    });
    const suggestPeople = (limit = 3) => suggestionSorted.slice(0, Math.max(0, limit));

    // Build skill suggestions list (current matrix stations + station assignments)
    const skillOptions = Array.from(new Set(
        (state.matrixStations || [])
            .concat(state.stations.map(s => s.matrixName).filter(Boolean))
            .filter(Boolean)
    ));
    let skillListEl = document.getElementById("skillOptions");
    if (!skillListEl) {
        skillListEl = document.createElement("datalist");
        skillListEl.id = "skillOptions";
        document.body.appendChild(skillListEl);
    }
    skillListEl.innerHTML = skillOptions.map(opt => `<option value="${opt}">`).join("");

    hosts.forEach((host) => {
        host.innerHTML = "";
        const skillInputs = [];

        state.stations.forEach((st, idx) => {
            const row = document.createElement("div");
            row.className = "item station-card";
            if (isAdminBarVisible()) {
                row.draggable = true;
                row.addEventListener("dragstart", (e) => {
                    dragState.rowFrom = idx;
                    e.dataTransfer?.setData("text/plain", String(idx));
                    row.classList.add("dragging");
                });
                row.addEventListener("dragend", () => {
                    dragState.rowFrom = null;
                    row.classList.remove("dragging");
                });
            }
            const left = document.createElement("div");
            left.className = "station-header";
            const swatch = document.createElement("span");
            swatch.style.display = "inline-block";
            swatch.style.width = "14px";
            swatch.style.height = "14px";
            swatch.style.marginRight = "8px";
            swatch.style.borderRadius = "3px";
            if (st.style?.startsWith("#")) {
                swatch.style.backgroundColor = st.style;
                left.style.backgroundColor = `${st.style}CC`; // ~80% opacity
                left.style.borderColor = `${st.style}CC`;
            } else {
                swatch.className = st.style || "";
            }
            left.appendChild(swatch);
            const label = document.createElement("span");
            label.textContent = st.label;
            left.appendChild(label);
            if (st.icon) {
                const iconBox = document.createElement("div");
                iconBox.className = "station-icon";
                if (/^https?:\/\//i.test(st.icon)) {
                    const img = document.createElement("img");
                    img.alt = st.label;
                    img.src = st.icon;
                    iconBox.appendChild(img);
                } else if (/\.(png|jpg|jpeg|gif|svg)$/i.test(st.icon)) {
                    const img = document.createElement("img");
                    img.alt = st.label;
                    img.src = ICON_BASE + st.icon.replace(/^\.?\/*/, "");
                    iconBox.appendChild(img);
                } else {
                    iconBox.textContent = st.icon;
                }
                left.appendChild(iconBox);
            }
            row.appendChild(left);
            const body = document.createElement("div");
            body.className = "station-body";

            const right = document.createElement("div");
            right.className = "station-content";

            // Shift/day slots grid
            const slotTable = document.createElement("div");
            slotTable.className = "slot-table";

            state.shifts.forEach((shift, hIdx) => {
                const slotRow = document.createElement("div");
                slotRow.className = "slot-row";
                const dIdx = 0; // single slot per shift
                const shiftLabel = document.createElement("div");
                shiftLabel.className = "shift-chip";
                shiftLabel.textContent = shift.label;
                slotRow.appendChild(shiftLabel);
                const slotCell = document.createElement("div");
                slotCell.className = "slot-cell slot-drop";
                slotCell.dataset.station = String(idx);
                slotCell.dataset.shift = String(hIdx);
                slotCell.dataset.day = String(dIdx);

                const cell = state.assignments?.[idx]?.[hIdx]?.[dIdx] || [];
                const persons = Array.isArray(cell) ? cell.slice(0, 2) : (cell && cell !== "------" ? [cell] : []);
                if (persons.length > 1) slotCell.classList.add("slot-multi");
                else slotCell.classList.remove("slot-multi");

                if (persons.length) {
                    persons.forEach(current => {
                        const badge = document.createElement("div");
                        badge.className = "person-badge" + (persons.length > 1 ? " person-badge-small" : "");
                        badge.draggable = true;
                        const avatar = createAvatarNode(current);
                        const nameEl = document.createElement("div");
                        nameEl.className = "person-name";
                        nameEl.textContent = current;
                        const quick = document.createElement("button");
                        quick.type = "button";
                        quick.className = "badge-quickpick";
                        quick.title = "Reassign";
                        quick.textContent = "➕";
                        quick.addEventListener("mousedown", (e) => e.stopPropagation());
                        quick.addEventListener("click", (e) => {
                            e.stopPropagation();
                            openPersonPicker(slotCell, (name) => {
                                assignPersonToSlot(idx, hIdx, dIdx, name);
                                renderAll();
                            }, e, state.stations[idx], state.shifts[hIdx], hIdx, dIdx);
                        });
                        badge.innerHTML = "";
                        badge.appendChild(avatar);
                        badge.appendChild(nameEl);
                        badge.appendChild(quick);
                        badge.addEventListener("dragstart", (e) => {
                            e.dataTransfer?.setData("text/plain", current);
                            e.dataTransfer?.setData("application/x-person", current);
                            dragState.person = current;
                            dragState.from = { station: idx, shift: hIdx, day: dIdx };
                        });
                        badge.addEventListener("dblclick", () => {
                            assignPersonToSlot(idx, hIdx, dIdx, "------");
                            renderAll();
                        });
                        slotCell.appendChild(badge);
                    });
                } else {
                    slotCell.classList.add("empty");
                    const placeholderBadge = document.createElement("div");
                    placeholderBadge.className = "person-badge muted";
                    const suggestions = suggestPeople(1);
                    if (suggestions.length) {
                        placeholderBadge.innerHTML = []
                            .concat(suggestions)
                            .map(txt => `<div class="person-name">Click to Assign</div>`)
                            .join("");
                    } else {
                        placeholderBadge.textContent = "assign";
                    }
                    const openPicker = (e) => {
                        e?.stopPropagation();
                        openPersonPicker(slotCell, (name) => {
                            assignPersonToSlot(idx, hIdx, dIdx, name);
                            renderAll();
                        }, e, state.stations[idx], state.shifts[hIdx], hIdx, dIdx);
                    };
                    placeholderBadge.addEventListener("click", openPicker);
                    slotCell.addEventListener("click", openPicker);
                    slotCell.appendChild(placeholderBadge);
                }

                slotCell.addEventListener("dragover", (e) => {
                    if (!dragState.person) return;
                    e.preventDefault();
                    slotCell.classList.add("slot-hover");
                });
                slotCell.addEventListener("dragleave", () => {
                    slotCell.classList.remove("slot-hover");
                });
                slotCell.addEventListener("drop", (e) => {
                    e.preventDefault();
                    slotCell.classList.remove("slot-hover");
                    const person = dragState.person || e.dataTransfer?.getData("application/x-person") || e.dataTransfer?.getData("text/plain");
                    if (!person) return;
                    assignPersonToSlot(idx, hIdx, dIdx, person);
                    const src = dragState.from;
                    if (src && (src.station !== idx || src.shift !== hIdx || src.day !== dIdx)) {
                        assignPersonToSlot(src.station, src.shift, src.day, "------", { silentDirty: true });
                    }
                    dragState.person = null;
                    dragState.from = null;
                    renderAll();
                });

                slotRow.appendChild(slotCell);

                slotTable.appendChild(slotRow);
            });

            right.appendChild(slotTable);
            body.appendChild(right);

            row.appendChild(body);

            if (isAdminBarVisible()) {
                const actions = document.createElement("div");
                actions.className = "station-actions";
                const editBtn = document.createElement("button");
                editBtn.type = "button";
                editBtn.textContent = "Edit";
                editBtn.addEventListener("click", () => openStationModal(st.id));
                actions.appendChild(editBtn);
                row.appendChild(actions);
            }

            if (st.style?.startsWith("#")) {
                row.style.backgroundColor = "";
                row.style.borderColor = `${st.style}55`;
                row.querySelectorAll(".slot-cell").forEach(el => {
                    el.style.borderColor = `${st.style}55`;
                    el.style.backgroundColor = "";
                });
            } else if (st.style) {
                row.classList.add(st.style);
            }

            if (isAdminBarVisible()) {
                row.addEventListener("dragover", (e) => {
                    e.preventDefault();
                    row.classList.add("drag-over");
                });
                row.addEventListener("dragleave", () => {
                    row.classList.remove("drag-over");
                });
                row.addEventListener("drop", (e) => {
                    e.preventDefault();
                    row.classList.remove("drag-over");
                    const from = dragState.rowFrom ?? Number(e.dataTransfer?.getData("text/plain"));
                    const to = idx;
                    if (Number.isFinite(from) && from !== to) reorderStations(from, to);
                    dragState.rowFrom = null;
                });
            }

            host.appendChild(row);
        });

        // Add-new badge
        const addCard = document.createElement("div");
        addCard.className = "item add-card";
        addCard.classList.add("admin-only");
        addCard.style.cursor = "pointer";
        addCard.innerHTML = `
      <div style="display:flex;flex-direction:column;align-items:center;justify-content:center;height:100%;gap:8px;text-align:center;">
        <div style="width:42px;height:42px;border-radius:12px;border:1px dashed var(--grid-strong);display:flex;align-items:center;justify-content:center;font-size:28px;color:var(--muted);">+</div>
        <div class="muted">Add station</div>
      </div>
    `;
        addCard.addEventListener("click", () => {
            openStationModal();
        });
        host.appendChild(addCard);

    });
}

function closePersonPicker() {
    if (personPickerCleanup) {
        personPickerCleanup();
        personPickerCleanup = null;
    }
    if (personPickerEl) {
        personPickerEl.remove();
        personPickerEl = null;
    }
    closeShiftMenu();
}

function openPersonPicker(anchorEl, onSelect, evt = null, station = null, shift = null, hIdx = null, dIdx = null) {
    if (!anchorEl || typeof onSelect !== "function") return;
    let names = state.people
        .map(p => (p || "").trim())
        .filter(p => p && p !== "------")
        .filter(p => !(state.absentPeople || []).includes(p));

    // Remove people already assigned in this shift/day to any station
    if (Number.isInteger(hIdx) && Number.isInteger(dIdx)) {
        const unavailable = new Set();
        const S = state.stations.length;
        state.assignments = normalizeAssignments(state.assignments, S, state.shifts.length, state.days.length);
        for (let s = 0; s < S; s++) {
            const personAt = state.assignments?.[s]?.[hIdx]?.[dIdx];
            const persons = Array.isArray(personAt) ? personAt : [personAt];
            persons.forEach(p => { if (p && p !== "------") unavailable.add(p); });
        }
        names = names.filter(n => !unavailable.has(n));
    }

    if (!names.length) return;

    closePersonPicker();

    // Compute last-worked per person for this station+shift to highlight longest idle (oldest or never worked)
    let maxDaysAgo = -1;
    const lastByPerson = new Map();
    if (station && shift) {
        const stationId = station.id;
        const shiftId = shift.id;
        for (const name of names) {
            const lw = lastWorkedShift(name, stationId, shiftId); // ISO or null
            lastByPerson.set(name, lw);
            const daysAgo = lw ? daysBetweenISO(lw, isoToday()) : Number.POSITIVE_INFINITY;
            if (daysAgo > maxDaysAgo) maxDaysAgo = daysAgo;
        }
    }

    const picker = document.createElement("div");
    picker.className = "person-picker";

    const anchor = (() => {
        if (evt) return { x: (evt.clientX || 0) + window.scrollX, y: (evt.clientY || 0) + window.scrollY };
        const rect = anchorEl.getBoundingClientRect();
        return { x: rect.left + window.scrollX + rect.width / 2, y: rect.top + window.scrollY + rect.height / 2 };
    })();

    picker.style.left = `${anchor.x}px`;
    picker.style.top = `${anchor.y}px`;
    picker.style.transform = "translate(-50%, -50%)";

    names.forEach(name => {
        const btn = document.createElement("button");
        btn.type = "button";
        btn.textContent = name;
        if (maxDaysAgo >= 0) {
            const lw = lastByPerson.get(name);
            const daysAgo = lw ? daysBetweenISO(lw, isoToday()) : Number.POSITIVE_INFINITY;
            if (daysAgo === maxDaysAgo) btn.style.fontWeight = "700";
        }
        btn.addEventListener("click", () => {
            onSelect(name);
            closePersonPicker();
        });
        picker.appendChild(btn);
    });

    document.body.appendChild(picker);
    picker.focus({ preventScroll: true });

    const handleOutside = (ev) => {
        if (!picker.contains(ev.target)) {
            closePersonPicker();
        }
    };
    const handleEsc = (ev) => {
        if (ev.key === "Escape") {
            closePersonPicker();
        }
    };

    setTimeout(() => document.addEventListener("click", handleOutside, true), 0);
    document.addEventListener("keydown", handleEsc);

    personPickerEl = picker;
    personPickerCleanup = () => {
        document.removeEventListener("click", handleOutside, true);
        document.removeEventListener("keydown", handleEsc);
    };
}

function setStationSkill(stationId, skillNameRaw, opts = {}) {
    const st = state.stations.find(s => s.id === stationId);
    if (!st) return;
    const skillName = (skillNameRaw || "").trim();
    const changed = st.matrixName !== skillName;
    st.matrixName = skillName;

    // Ensure skill exists in matrix list when non-empty
    if (skillName) {
        state.matrixStations = Array.from(new Set([...(state.matrixStations || []), skillName]));
    }

    if (!opts.silent && changed) {
        ensureShape();
        save();
        renderAll();
    }
    return changed;
}

function assignPersonToSlot(sIdx, hIdx, dIdx, person, opts = {}) {
    const S = state.stations.length;
    const H = state.shifts.length;
    const D = state.days.length;
    if (sIdx < 0 || sIdx >= S || hIdx < 0 || hIdx >= H || dIdx < 0 || dIdx >= D) return;
    state.assignments = normalizeAssignments(state.assignments, S, H, D);

    const cell = Array.isArray(state.assignments[sIdx][hIdx][dIdx])
        ? state.assignments[sIdx][hIdx][dIdx].slice(0, 2)
        : [];

    if (person === "------" || !person) {
        state.assignments[sIdx][hIdx][dIdx] = [];
    } else {
        // Ensure person unique across stations this shift/day (allow up to 2 in the target slot)
        for (let s = 0; s < S; s++) {
            if (s === sIdx) continue;
            const c = state.assignments[s][hIdx][dIdx];
            if (Array.isArray(c) && c.includes(person)) {
                state.assignments[s][hIdx][dIdx] = c.filter(p => p !== person);
            } else if (c === person) {
                state.assignments[s][hIdx][dIdx] = [];
            }
        }
        if (!cell.includes(person)) cell.push(person);
        state.assignments[sIdx][hIdx][dIdx] = cell.slice(-2); // cap at 2
    }

    state.weekDrafts[state.weekStartISO] = state.assignments;
    if (!opts.silentDirty) dirty();
}

function openShiftMenu(anchorEl, person, group) {
    if (!anchorEl || !person || !group) return;
    closeShiftMenu();
    const stationIds = (group.stationIds || []).filter(Boolean);
    const validStations = stationIds
        .map(id => state.stations.findIndex(s => s.id === id))
        .filter(idx => idx >= 0);
    if (!validStations.length) return;

    shiftMenuEl = document.createElement("div");
    shiftMenuEl.className = "shift-menu";
    shiftMenuEl.innerHTML = `
    <div class="shift-menu-title">Assign ${person}</div>
    <div class="shift-menu-sub">Group: ${group.label || group.id}</div>
    <div class="shift-menu-list">
      ${state.shifts.map((sh, idx) => `<button type="button" data-shift="${idx}">${sh.label || sh.id}</button>`).join("")}
    </div>
  `;

    const rect = anchorEl.getBoundingClientRect();
    shiftMenuEl.style.top = `${rect.bottom + 6}px`;
    shiftMenuEl.style.left = `${rect.left}px`;

    shiftMenuEl.querySelectorAll("button[data-shift]").forEach(btn => {
        btn.addEventListener("click", () => {
            const hIdx = Number(btn.dataset.shift);
            const targetIdx = validStations[Math.floor(Math.random() * validStations.length)];
            assignPersonToSlot(targetIdx, hIdx, 0, person);
            state.weekDrafts[state.weekStartISO] = state.assignments;
            save();
            renderAll();
            closeShiftMenu();
        });
    });

    shiftMenuCleanup = (ev) => {
        if (!shiftMenuEl) return;
        const inside = shiftMenuEl.contains(ev?.target);
        if (!inside) closeShiftMenu();
    };
    document.addEventListener("mousedown", shiftMenuCleanup);
    document.body.appendChild(shiftMenuEl);
}

function closeShiftMenu() {
    if (shiftMenuCleanup) {
        document.removeEventListener("mousedown", shiftMenuCleanup);
        shiftMenuCleanup = null;
    }
    if (shiftMenuEl) {
        shiftMenuEl.remove();
        shiftMenuEl = null;
    }
}

function removeStationByIndex(idx) {
    if (!Number.isFinite(idx)) return;
    if (idx < 0 || idx >= state.stations.length) return;
    const st = state.stations[idx];
    if (!st || st.id === "station-default") return;

    state.stations.splice(idx, 1);

    // remove station dimension from assignments
    if (Array.isArray(state.assignments) && state.assignments.length) {
        state.assignments.splice(idx, 1);
    }

    // remove from week drafts
    if (state.weekDrafts && typeof state.weekDrafts === "object") {
        Object.keys(state.weekDrafts).forEach(key => {
            const draft = state.weekDrafts[key];
            if (Array.isArray(draft) && draft.length > idx) {
                draft.splice(idx, 1);
            }
        });
    }

    // strip from worklog
    state.workLog = state.workLog.filter(r => r.stationId !== st.id);

    ensureShape();
    save();
    renderAll();
}

function reorderStations(fromIdx, toIdx) {
    if (fromIdx === toIdx) return;
    const len = state.stations.length;
    if (fromIdx < 0 || toIdx < 0 || fromIdx >= len || toIdx >= len) return;

    const move = (arr) => {
        if (!Array.isArray(arr)) return arr;
        if (arr.length !== len) return arr;
        const [item] = arr.splice(fromIdx, 1);
        arr.splice(toIdx, 0, item);
        return arr;
    };

    // Reorder stations array
    move(state.stations);

    // Reorder current assignments (station dimension)
    const reorderAssignments = (matrix) => {
        if (!Array.isArray(matrix)) return matrix;
        return move(matrix);
    };
    reorderAssignments(state.assignments);

    // Reorder all saved week drafts
    if (state.weekDrafts && typeof state.weekDrafts === "object") {
        Object.keys(state.weekDrafts).forEach(key => {
            reorderAssignments(state.weekDrafts[key]);
        });
    }

    ensureShape();
    save();
    renderAll();
}

function renderShifts() {
    const host = document.getElementById("shiftList");
    if (!host) return;
    host.innerHTML = "";
    state.shifts.forEach(sh => {
        const row = document.createElement("div");
        row.className = "item";
        const left = document.createElement("div");
        left.textContent = `${sh.label} (${sh.time})`;
        row.appendChild(left);
        const right = document.createElement("div");
        const btn = document.createElement("button");
        btn.type = "button";
        btn.textContent = "Remove";
        btn.addEventListener("click", () => {
            if (!confirm(`Remove shift "${sh.label}"? This clears its assignments and history.`)) return;
            const idx = state.shifts.findIndex(s => s.id === sh.id);
            if (idx >= 0) state.shifts.splice(idx, 1);
            state.workLog = state.workLog.filter(r => r.shiftId !== sh.id);
            ensureShape();
            save();
            renderAll();
        });
        right.appendChild(btn);
        row.appendChild(right);
        host.appendChild(row);
    });
}

function reorderGroups(fromIdx, toIdx) {
    if (fromIdx === toIdx) return;
    const len = state.groups?.length || 0;
    if (fromIdx < 0 || toIdx < 0 || fromIdx >= len || toIdx >= len) return;
    const [item] = state.groups.splice(fromIdx, 1);
    state.groups.splice(toIdx, 0, item);
    save();
    renderGroups();
    renderMatrix();
}

/* =========================
   People ops
========================= */
function removePerson(name) {
    if (name === "------") return;

    state.people = state.people.filter(p => p !== name);
    if (Array.isArray(state.absentPeople)) {
        state.absentPeople = state.absentPeople.filter(p => p !== name);
    }

    // clear assignments using that name
    for (let s = 0; s < state.stations.length; s++) {
        for (let h = 0; h < state.shifts.length; h++) {
            for (let d = 0; d < state.days.length; d++) {
                const cell = state.assignments[s][h][d];
                if (Array.isArray(cell)) {
                    state.assignments[s][h][d] = cell.filter(p => p !== name);
                } else if (cell === name) {
                    state.assignments[s][h][d] = [];
                }
            }
        }
    }

    // clear week drafts containing that name
    if (state.weekDrafts && typeof state.weekDrafts === "object") {
        Object.entries(state.weekDrafts).forEach(([weekISO, draft]) => {
            if (!Array.isArray(draft)) return;
            for (let s = 0; s < draft.length; s++) {
                for (let h = 0; h < (draft[s] || []).length; h++) {
                    for (let d = 0; d < (draft[s][h] || []).length; d++) {
                        const cell = draft[s][h][d];
                        if (Array.isArray(cell)) {
                            draft[s][h][d] = cell.filter(p => p !== name);
                        } else if (cell === name) {
                            draft[s][h][d] = [];
                        }
                    }
                }
            }
            state.weekDrafts[weekISO] = draft;
        });
    }

    // clear worklog entries for that name
    if (Array.isArray(state.workLog)) {
        state.workLog = state.workLog.filter(r => r.person !== name);
    }

    if (state.peopleAvatars && typeof state.peopleAvatars === "object") {
        delete state.peopleAvatars[name];
    }

    save();
    renderAll();
}

/* =========================
   WorkLog → last worked + heat
========================= */
function lastWorkedShift(person, stationId, shiftId) {
    let best = null;

    // Historical worklog
    for (const r of state.workLog) {
        if (r.person !== person) continue;
        if (r.stationId !== stationId) continue;
        if (r.shiftId !== shiftId) continue;
        if (!best || r.dateISO > best) best = r.dateISO;
    }

    // Current live grid (unsaved, current week)
    try {
        const weekDates = state.days.map((_, d) => addDaysISO(state.weekStartISO, d));
        for (let s = 0; s < state.stations.length; s++) {
            if (state.stations[s]?.id !== stationId) continue;
            for (let h = 0; h < state.shifts.length; h++) {
                if (state.shifts[h]?.id !== shiftId) continue;
                for (let d = 0; d < state.days.length; d++) {
                    const personAt = state.assignments?.[s]?.[h]?.[d];
                    if (personAt !== person) continue;
                    const iso = weekDates[d];
                    if (iso && (!best || iso > best)) best = iso;
                }
            }
        }
    } catch {
        // ignore draft merge errors
    }

    // Week drafts (other weeks)
    try {
        const entries = Object.entries(state.weekDrafts || {});
        const S = state.stations.length;
        const H = state.shifts.length;
        const D = state.days.length;
        for (const [weekStartISO, draft] of entries) {
            const grid = normalizeAssignments(draft, S, H, D);
            const weekDates = state.days.map((_, d) => addDaysISO(weekStartISO, d));
            for (let s = 0; s < S; s++) {
                if (state.stations?.[s]?.id !== stationId) continue;
                for (let h = 0; h < H; h++) {
                    if (state.shifts?.[h]?.id !== shiftId) continue;
                    for (let d = 0; d < D; d++) {
                        const personAt = grid?.[s]?.[h]?.[d];
                        if (personAt !== person) continue;
                        const iso = weekDates[d];
                        if (iso && (!best || iso > best)) best = iso;
                    }
                }
            }
        }
    } catch {
        // ignore
    }

    return best;
}

function lastWorkedGrouped(person, groupStation) {
    let best = null;
    const stationIds = (groupStation.stationIds && groupStation.stationIds.length)
        ? groupStation.stationIds
        : state.stations.map(s => s.id);

    const consider = (iso) => {
        if (iso && (!best || iso > best)) best = iso;
    };

    // WorkLog history
    for (const r of state.workLog) {
        if (r.person !== person) continue;
        if (!stationIds.includes(r.stationId)) continue;
        consider(r.dateISO);
    }

    // Include drafts (all weeks, including current)
    try {
        const S = state.stations.length;
        const H = state.shifts.length;
        const D = state.days.length;
        const entries = Object.entries(state.weekDrafts || {});
        for (const [weekStartISO, draft] of entries) {
            const grid = normalizeAssignments(draft, S, H, D);
            const weekDates = state.days.map((_, d) => addDaysISO(weekStartISO, d));
            for (let s = 0; s < S; s++) {
                const stationId = state.stations?.[s]?.id;
                if (!stationIds.includes(stationId)) continue;
                for (let h = 0; h < H; h++) {
                    for (let d = 0; d < D; d++) {
                        const cell = grid?.[s]?.[h]?.[d];
                        const persons = Array.isArray(cell) ? cell : [cell];
                        if (!persons.includes(person)) continue;
                        consider(weekDates[d]);
                    }
                }
            }
        }
    } catch {
        // ignore draft merge errors
    }

    return best;
}

// Legend rule: <1 week green, >1 week amber, >2 weeks red
function heatClassFromLastISO(lastISO) {
    if (!lastISO) return "heat-r";
    const daysAgo = daysBetweenISO(lastISO, isoToday());
    if (daysAgo <= 2) return "heat-g";
    if (daysAgo <= 3) return "heat-a";
    return "heat-r";
}

/* =========================
   Date formatting (EU)
========================= */
function formatDateEU(iso) {
    if (!iso) return "";
    const [y, m, d] = String(iso).split("-");
    if (!y || !m || !d) return iso;
    return `${d}/${m}/${y}`;
}

function dayNameFromISO(iso) {
    if (!iso) return "";
    const d = new Date(iso + "T00:00:00");
    if (Number.isNaN(d.getTime())) return "";
    return d.toLocaleDateString(undefined, { weekday: "long" });
}

/* =========================
   Helpers
========================= */
function setStatus(txt) {
    const el = document.getElementById("status");
    if (el) el.textContent = txt;
}

function scheduleAutoSave() {
    if (autoSaveTimer) clearTimeout(autoSaveTimer);
    setStatus("Saving...");
    autoSaveTimer = setTimeout(() => {
        autoSaveTimer = null;
        save();
    }, AUTOSAVE_DELAY_MS);
}

function dirty() {
    isDirty = true;
    scheduleAutoSave();
}

function isoToday() {
    const d = new Date();
    d.setMinutes(d.getMinutes() - d.getTimezoneOffset());
    return d.toISOString().slice(0, 10);
}

function isoToWeekInput(iso) {
    return iso || "";
}

function isoFromWeekInput(dateValue) {
    const iso = (dateValue || "").split("T")[0];
    if (!/^\d{4}-\d{2}-\d{2}$/.test(iso)) return isoToday();
    return iso;
}

function prettyDate(iso) {
    const d = new Date((iso || isoToday()) + "T00:00:00");
    const day = String(d.getDate()).padStart(2, "0");
    const month = d.toLocaleString("default", { month: "long" });
    const year = d.getFullYear();
    return `${day} ${month} ${year}`;
}

// Returns the Monday of the week containing the given ISO date
function isoWeekStart(iso) {
    const d = new Date(iso + "T00:00:00");
    const day = d.getDay(); // 0 = Sunday, 1 = Monday
    const diff = (day === 0 ? -6 : 1 - day);
    d.setDate(d.getDate() + diff);
    d.setMinutes(d.getMinutes() - d.getTimezoneOffset());
    return d.toISOString().slice(0, 10);
}

function addDaysISO(startISO, plusDays) {
    const d = new Date(startISO + "T00:00:00");
    d.setDate(d.getDate() + plusDays);
    d.setMinutes(d.getMinutes() - d.getTimezoneOffset());
    return d.toISOString().slice(0, 10);
}

function daysBetweenISO(olderISO, newerISO) {
    const a = new Date(olderISO + "T00:00:00");
    const b = new Date(newerISO + "T00:00:00");
    return Math.floor((b - a) / (1000 * 60 * 60 * 24));
}

function dayName(iso) {
    const d = new Date(iso + "T00:00:00");
    return d.toLocaleString(undefined, { weekday: "long" });
}

function clampLockHour(val) {
    if (isNaN(val)) return 18;
    if (val < -1) return -1;
    if (val > 23) return 23;
    return val;
}

function syncSheetHeight() {
    const sheet = document.querySelector(".sheet");
    if (!sheet) return;
    const front = sheet.querySelector(".sheet-front");
    const back = sheet.querySelector(".sheet-back");
    const frontH = front ? front.scrollHeight : 0;
    const backH = back ? back.scrollHeight : 0;
    const target = Math.max(frontH, backH, 320); // ensure base height
    sheet.style.height = `${target}px`;
}


function validateStateOrThrow(obj) {
    if (typeof obj !== "object" || obj === null) throw new Error("Root is not an object");
    if (!Array.isArray(obj.days) || obj.days.length < 1) throw new Error("days must be a non-empty array");
    if (!Array.isArray(obj.stations)) throw new Error("stations missing");
    if (!Array.isArray(obj.shifts)) throw new Error("shifts missing");
    obj.lockHour = clampLockHour(obj.lockHour ?? -1);
    if (typeof obj.weekDrafts !== "object" || obj.weekDrafts === null) obj.weekDrafts = {};
    if (typeof obj.peopleAvatars !== "object" || obj.peopleAvatars === null) obj.peopleAvatars = {};
    if (!Array.isArray(obj.absentPeople)) obj.absentPeople = [];
    return obj;
}

function snapshotBackup(serializedState) {
    try {
        const backupsRaw = localStorage.getItem(KEY + "_backups");
        const backups = backupsRaw ? JSON.parse(backupsRaw) : [];
        const entry = serializedState
            ? { ts: Date.now(), data: serializedState }
            : { ts: Date.now(), state };
        backups.unshift(entry);
        const limited = backups.slice(0, 3);
        localStorage.setItem(KEY + "_backups", JSON.stringify(limited));
    } catch {
        // best-effort; ignore backup failures
    }
}

function trimWeekDrafts(limit) {
    try {
        if (!state.weekDrafts || typeof state.weekDrafts !== "object") return 0;
        const entries = Object.entries(state.weekDrafts)
            .filter(([k]) => /^\d{4}-\d{2}-\d{2}$/.test(k)) // only ISO keys
            .sort((a, b) => b[0].localeCompare(a[0])); // newest first
        if (entries.length <= limit) return 0;
        const trimmed = Object.fromEntries(entries.slice(0, limit));
        state.weekDrafts = trimmed;
        return entries.length - limit;
    } catch {
        return 0;
    }
}

function slugify(str) {
    return String(str || "")
            .toLowerCase()
            .replace(/[^a-z0-9]+/g, "-")
            .replace(/(^-|-$)/g, "")
        || "item";
}

function toTitleCase(name) {
    return String(name || "")
        .trim()
        .toLowerCase()
        .replace(/\b\w/g, ch => ch.toUpperCase());
}

function applyStationColor(el, station, isCell = false) {
    if (!el || !station) return;
    if (station.style?.startsWith("#")) {
        el.style.backgroundColor = station.style;
        el.style.borderColor = "#000";
        el.style.color = "#0b0f14";
        el.style.fontWeight = "700";
        if (!isCell) el.style.textAlign = "center";
    } else if (station.style) {
        el.classList.add(station.style);
    }
}

// Override: multi-step install wizard
function showInstallPage() {
    document.body.innerHTML = `
  <div style="max-width:640px;margin:50px auto;font-family:Verdana,Segoe UI,Arial,sans-serif;color:#e6eefc;background:#0b1220;border:1px solid #223044;border-radius:14px;padding:24px;box-shadow:0 12px 34px rgba(0,0,0,.45);">
    <h2 style="margin-top:0;">Planning App Setup</h2>
    <p>No data file found (<code>planning-state.json</code>). Start the local server (<code>node server.js</code>), then step through to seed initial data.</p>
    <div id="installStepLabel" style="margin:10px 0;font-weight:700;"></div>
    <div id="installContent"></div>
    <div style="display:flex;gap:8px;margin-top:14px;">
      <button id="btnPrev" style="padding:8px 12px;border-radius:8px;border:1px solid #223044;background:#131d32;color:#e6eefc;cursor:pointer;">Back</button>
      <div style="flex:1"></div>
      <button id="btnNext" style="padding:8px 12px;border-radius:8px;border:1px solid #446bff;background:#1e2d4f;color:#fff;cursor:pointer;">Next</button>
    </div>
    <div id="installStatus" style="margin-top:10px;color:#9bb0c9;"></div>
  </div>`;

    const stepLabel = document.getElementById("installStepLabel");
    const content = document.getElementById("installContent");
    const btnPrev = document.getElementById("btnPrev");
    const btnNext = document.getElementById("btnNext");
    const statusEl = document.getElementById("installStatus");

    const people = [];
    const roles = [];
    const stations = [];
    const shifts = [];
    let step = 0; // 0=people,1=roles,2=stations,3=shifts,4=finish
    const titles = ["Step 1: People", "Step 2: Roles", "Step 3: Stations", "Step 4: Shifts", "Step 5: Finish"];

    const templates = {
        people: () => `
      <div style="border:1px solid #223044;border-radius:10px;padding:10px;">
        <h4 style="margin:6px 0;">Add people</h4>
        <div style="display:flex;gap:8px;align-items:center;margin-bottom:8px;">
          <input id="installPersonInput" class="inp" style="padding:6px 8px;" placeholder="Person name..." />
          <button id="btnInstallAddPerson" style="padding:6px 10px;border-radius:8px;border:1px solid #446bff;background:#1e2d4f;color:#fff;cursor:pointer;">Add</button>
        </div>
        <ul id="installPeopleList" style="list-style:none;padding-left:0;margin:0;max-height:160px;overflow:auto;border:1px solid #223044;border-radius:8px;">
          ${people.map(p => `<li style="padding:6px 8px;border-bottom:1px solid #223044;">${p}</li>`).join("") || '<li style="padding:6px 8px;color:#9bb0c9;">(none yet)</li>'}
        </ul>
      </div>`,
        roles: () => `
      <div style="border:1px solid #223044;border-radius:10px;padding:10px;">
        <h4 style="margin:6px 0;">Add roles (skills)</h4>
        <div style="display:flex;gap:8px;align-items:center;margin-bottom:8px;">
          <input id="installRoleName" class="inp" style="padding:6px 8px;flex:1;min-width:140px;" placeholder="Role name..." />
          <button id="btnInstallAddRole" style="padding:6px 10px;border-radius:8px;border:1px solid #446bff;background:#1e2d4f;color:#fff;cursor:pointer;">Add</button>
        </div>
        <ul id="installRolesList" style="list-style:none;padding-left:0;margin:0;max-height:160px;overflow:auto;border:1px solid #223044;border-radius:8px;">
          ${roles.map(r => `<li style="padding:6px 8px;border-bottom:1px solid #223044;display:flex;align-items:center;gap:8px;">
              <span style="display:inline-block;width:12px;height:12px;border:1px solid #223044;border-radius:3px;background:#223044;"></span>
              <span>${r}</span>
            </li>`).join("") || '<li style="padding:6px 8px;color:#9bb0c9;">(none yet)</li>'}
        </ul>
        <p style="color:#9bb0c9;margin:8px 0 0;">Roles appear as skills in the matrix. You will assign a role to each station next.</p>
      </div>`,
        stations: () => `
      <div style="border:1px solid #223044;border-radius:10px;padding:10px;">
        <h4 style="margin:6px 0;">Add stations</h4>
        <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;margin-bottom:8px;">
          <input id="installStationName" class="inp" style="flex:1;min-width:120px;padding:6px 8px;" placeholder="Station name..." />
          <input id="installStationColor" type="color" value="#7f7f7f" style="width:46px;height:36px;border:1px solid #223044;border-radius:6px; padding:0;" />
          <select id="installStationRole" class="inp" style="min-width:150px;padding:6px 8px;">
            ${roles.length ? "" : '<option value="">No roles yet</option>'}
            ${roles.map(r => `<option value="${r}">${r}</option>`).join("")}
          </select>
          <button id="btnInstallAddStation" style="padding:6px 10px;border-radius:8px;border:1px solid #446bff;background:#1e2d4f;color:#fff;cursor:pointer;">Add</button>
        </div>
        <ul id="installStationsList" style="list-style:none;padding-left:0;margin:0;max-height:160px;overflow:auto;border:1px solid #223044;border-radius:8px;">
          ${stations.map(s => `
            <li style="padding:6px 8px;border-bottom:1px solid #223044;display:flex;align-items:center;gap:8px;">
              <span style="display:inline-block;width:14px;height:14px;border:1px solid #223044;border-radius:3px;background:${s.style};"></span>
              <span>${s.label}</span>
              <span style="margin-left:auto;padding:2px 8px;border-radius:12px;border:1px solid #223044;color:#9bb0c9;">${s.matrixName || "Unassigned"}</span>
            </li>`).join("") || '<li style="padding:6px 8px;color:#9bb0c9;">(none yet)</li>'}
        </ul>
      </div>`,
        shifts: () => `
      <div style="border:1px solid #223044;border-radius:10px;padding:10px;">
        <h4 style="margin:6px 0;">Add shifts</h4>
        <div style="display:flex;gap:8px;align-items:center;margin-bottom:8px;">
          <input id="installShiftInput" class="inp" style="padding:6px 8px;" placeholder="08:00" />
          <button id="btnInstallAddShift" style="padding:6px 10px;border-radius:8px;border:1px solid #446bff;background:#1e2d4f;color:#fff;cursor:pointer;">Add</button>
        </div>
        <ul id="installShiftsList" style="list-style:none;padding-left:0;margin:0;max-height:160px;overflow:auto;border:1px solid #223044;border-radius:8px;">
          ${shifts.map(sh => `<li style="padding:6px 8px;border-bottom:1px solid #223044;">${sh.label}</li>`).join("") || '<li style="padding:6px 8px;color:#9bb0c9;">(none yet)</li>'}
        </ul>
      </div>`,
        finish: () => `
      <div style="border:1px solid #223044;border-radius:10px;padding:10px;">
        <h4 style="margin:6px 0;">Review</h4>
        <p style="color:#9bb0c9;">People: ${people.length}, Roles: ${roles.length}, Stations: ${stations.length}, Shifts: ${shifts.length}</p>
        <button id="btnInitData" style="margin-top:8px;padding:10px 14px;border-radius:10px;border:1px solid #446bff;background:#1e2d4f;color:#fff;cursor:pointer;">Create data file and continue</button>
      </div>`
    };

    function renderStep() {
        if (!content || !stepLabel || !btnPrev || !btnNext) return;
        stepLabel.textContent = titles[step];
        content.innerHTML = step === 0 ? templates.people()
            : step === 1 ? templates.roles()
                : step === 2 ? templates.stations()
                    : step === 3 ? templates.shifts()
                        : templates.finish();

        btnPrev.disabled = step === 0;
        btnNext.textContent = step === titles.length - 1 ? "Finish" : "Next";

        document.getElementById("btnInstallAddPerson")?.addEventListener("click", () => {
            const val = toTitleCase((document.getElementById("installPersonInput")?.value || "").trim());
            if (!val) return;
            people.push(val);
            const inp = document.getElementById("installPersonInput");
            if (inp) inp.value = "";
            renderStep();
        });

        document.getElementById("btnInstallAddRole")?.addEventListener("click", () => {
            const name = toTitleCase((document.getElementById("installRoleName")?.value || "").trim());
            if (!name) return;
            if (!roles.some(r => r.toLowerCase() === name.toLowerCase())) roles.push(name);
            const inp = document.getElementById("installRoleName");
            if (inp) inp.value = "";
            renderStep();
        });

        document.getElementById("btnInstallAddStation")?.addEventListener("click", () => {
            const name = toTitleCase((document.getElementById("installStationName")?.value || "").trim());
            if (!name) return;
            const color = (document.getElementById("installStationColor")?.value || "#7f7f7f").trim();
            const chosenRole = (document.getElementById("installStationRole")?.value || "").trim();
            const matrixName = chosenRole || name;
            stations.push({ id: "station-" + slugify(name), label: name, style: color, matrixName });
            const inp = document.getElementById("installStationName");
            if (inp) inp.value = "";
            renderStep();
        });

        document.getElementById("btnInstallAddShift")?.addEventListener("click", () => {
            const label = (document.getElementById("installShiftInput")?.value || "").trim();
            if (!label) return;
            shifts.push({ id: "shift-" + slugify(label), label, time: label });
            const inp = document.getElementById("installShiftInput");
            if (inp) inp.value = "";
            renderStep();
        });

        document.getElementById("btnInitData")?.addEventListener("click", createAndContinue);
    }

    async function createAndContinue() {
        statusEl.textContent = "Creating...";
        try {
            state = {
                weekStartISO: isoWeekStart(isoToday()),
                defaultWeekMode: "current",
                defaultWeekFixedISO: isoWeekStart(isoToday()),
                lockHour: -1,
                lockGraceMinutes: 0,
                lockDays: [],
                days: ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday"],
                shifts,
                stations,
                matrixStations: (roles.length ? roles : stations.map(s => s.matrixName)),
                people: ["------"].concat(people),
                peopleCaseMode: "none",
                enforceUniquePeople: true,
                assignments: [],
                workLog: [],
                weekDrafts: {},
                heatThresholds: { green: 2, amber: 3 },
                adminPassword: "admin",
                adminIdleMinutes: 10
            };
            ensureShape();
            await save();
            statusEl.textContent = "Created. Reloading...";
            location.reload();
        } catch (err) {
            console.error(err);
            statusEl.textContent = "Failed: " + (err?.message || err);
        }
    }

    btnPrev?.addEventListener("click", () => {
        if (step > 0) step--;
        renderStep();
    });
    btnNext?.addEventListener("click", () => {
        if (step < titles.length - 1) {
            step++;
            renderStep();
        } else {
            createAndContinue();
        }
    });

    renderStep();
}

/* =========================
   Week selection defaults
========================= */
function applyDefaultWeekIfNeeded() {
    const mode = state.defaultWeekMode || "current";
    const today = isoToday();
    let target = state.weekStartISO || today;

    switch (mode) {
        case "current":
            target = today;
            break;
        case "next":
            target = addDaysISO(today, 1);
            break;
        case "fixed":
            target = state.defaultWeekFixedISO || today;
            break;
        case "last": {
            const latestDraft = Object.keys(state.weekDrafts || {})
                .filter(k => /^\d{4}-\d{2}-\d{2}$/.test(k))
                .sort()
                .pop();
            if (state.lastWeekStartISO) {
                target = state.lastWeekStartISO;
            } else if (latestDraft) {
                target = latestDraft;
            } else {
                target = today;
            }
            break;
        }
        default:
            target = today;
            break;
    }

    state.weekStartISO = target;
}

// Locking removed; always editable
function isDayLocked() { return false; }
async function populateIconSelect() {
    if (!stationIconSelect) return;
    try {
        if (availableIcons.length === 0) {
            const resp = await fetch(`${ICON_BASE}manifest.json`, { cache: "no-store" }).catch(() => null);
            if (resp && resp.ok) {
                const list = await resp.json();
                if (Array.isArray(list)) availableIcons = list;
            }
        }
    } catch (err) {
        console.warn("Icon manifest load failed", err);
    }
    if (availableIcons.length === 0) {
        availableIcons = DEFAULT_ICONS;
    }
    const opts = ['<option value="">(No icon)</option>']
        .concat(availableIcons.map(f => `<option value="${f}">${f}</option>`));
    stationIconSelect.innerHTML = opts.join("");
}

async function loadAvatarList() {
    try {
        const resp = await fetch(`${AVATAR_BASE}manifest.json`, { cache: "no-store" }).catch(() => null);
        if (resp && resp.ok) {
            const list = await resp.json();
            if (Array.isArray(list)) availableAvatars = list;
        }
    } catch (err) {
        console.warn("Avatar manifest load failed", err);
    }
}

function personInitials(name) {
    const parts = String(name || "").trim().split(/\s+/).filter(Boolean);
    if (parts.length === 0) return "";
    if (parts.length === 1) return parts[0].slice(0, 2).toUpperCase();
    return (parts[0][0] + parts[parts.length - 1][0]).toUpperCase();
}

function personAvatarColor(name) {
    const palette = ["#E87331", "#4D93D9", "#D86DCD", "#FFC000", "#92D050", "#7f7f7f"];
    let hash = 0;
    for (const ch of String(name || "")) {
        hash = ((hash << 5) - hash) + ch.charCodeAt(0);
        hash |= 0;
    }
    return palette[Math.abs(hash) % palette.length];
}

function personAvatarSrc(name) {
    if (!name) return "";
    return state.peopleAvatars?.[name] || "";
}

function createAvatarNode(name) {
    const node = document.createElement("div");
    node.className = "person-avatar";
    const src = personAvatarSrc(name);
    if (src) {
        const img = document.createElement("img");
        img.alt = name;
        img.src = AVATAR_BASE + src;
        node.appendChild(img);
    } else {
        node.textContent = personInitials(name);
        node.style.backgroundColor = personAvatarColor(name);
    }
    return node;
}

function ensurePersonModal() {
    if (personModal) return;
    personModal = document.createElement("div");
    personModal.id = "personModal";
    personModal.className = "modal hidden";
    personModal.innerHTML = `
    <div class="modal-backdrop"></div>
    <div class="modal-card">
      <div class="modal-header">
        <div class="modal-title">Edit person</div>
        <button type="button" class="modal-close" aria-label="Close">×</button>
      </div>
      <div class="modal-body">
        <div class="row mb10">
          <input id="personNameEdit" class="inp" style="flex:1;" placeholder="Person name..." />
        </div>
        <div class="row mb10">
          <div id="personAvatarSelect" class="avatar-picker"></div>
        </div>
      </div>
      <div class="modal-footer">
        <div style="display:flex;gap:8px;justify-content:flex-end;width:100%;">
          <button type="button" id="btnDeletePerson" class="danger">Remove</button>
          <button type="button" id="btnSavePerson" class="primary">Save</button>
        </div>
      </div>
    </div>
  `;
    document.body.appendChild(personModal);
    personNameInput = personModal.querySelector("#personNameEdit");
    personAvatarSelect = personModal.querySelector("#personAvatarSelect");
    personModalSaveBtn = personModal.querySelector("#btnSavePerson");
    personModalDeleteBtn = personModal.querySelector("#btnDeletePerson");
    const closeBtn = personModal.querySelector(".modal-close");
    const backdrop = personModal.querySelector(".modal-backdrop");
    const hide = () => personModal.classList.add("hidden");
    closeBtn?.addEventListener("click", hide);
    backdrop?.addEventListener("click", hide);
    personModal.addEventListener("keydown", (e) => {
        if (e.key === "Escape") hide();
        if (e.key === "Enter" && e.target === personNameInput) {
            e.preventDefault();
            handleSavePerson();
        }
    });
    personModalSaveBtn?.addEventListener("click", handleSavePerson);
    personModalDeleteBtn?.addEventListener("click", () => {
        if (editingPersonName && confirm(`Remove ${editingPersonName}?`)) {
            removePerson(editingPersonName);
            hide();
        }
    });
}

function populatePersonAvatarSelect(currentAvatar = "") {
    if (!personAvatarSelect) return;
    personAvatarSelect.innerHTML = "";
    const makeThumb = (value, label) => {
        const div = document.createElement("div");
        div.className = "avatar-thumb";
        div.dataset.value = value;
        if (value === currentAvatar) div.classList.add("active");
        if (value) {
            const img = document.createElement("img");
            img.alt = label;
            img.src = AVATAR_BASE + value;
            div.appendChild(img);
        } else {
            div.textContent = "None";
        }
        div.addEventListener("click", () => {
            personAvatarSelect.querySelectorAll(".avatar-thumb").forEach(el => el.classList.remove("active"));
            div.classList.add("active");
            personAvatarSelect.dataset.selected = value;
        });
        return div;
    };
    personAvatarSelect.appendChild(makeThumb("", "(No avatar)"));
    availableAvatars.forEach(file => personAvatarSelect.appendChild(makeThumb(file, file)));
    personAvatarSelect.dataset.selected = currentAvatar || "";
}

function openPersonModal(personName) {
    ensurePersonModal();
    editingPersonName = personName;
    personNameInput.value = personName || "";
    const currentAvatar = personAvatarSrc(personName);
    populatePersonAvatarSelect(currentAvatar);
    personModal.classList.remove("hidden");
    personNameInput.focus();
}

function handleSavePerson() {
    if (!editingPersonName) return;
    const raw = (personNameInput?.value || "").trim();
    const newName = toTitleCase(raw);
    if (!newName) return;
    if (newName !== editingPersonName && state.people.some(p => p.toLowerCase() === newName.toLowerCase())) {
        alert("Name already exists.");
        return;
    }
    const selAvatar = personAvatarSelect?.dataset?.selected || "";
    // rename in people list
    state.people = state.people.map(p => p === editingPersonName ? newName : p);
    // assignments + drafts
    for (let s = 0; s < state.assignments.length; s++) {
        for (let h = 0; h < (state.assignments[s] || []).length; h++) {
            for (let d = 0; d < (state.assignments[s][h] || []).length; d++) {
                const cell = state.assignments[s][h][d];
                if (Array.isArray(cell)) {
                    state.assignments[s][h][d] = cell.map(p => p === editingPersonName ? newName : p);
                } else if (cell === editingPersonName) {
                    state.assignments[s][h][d] = [newName];
                }
            }
        }
    }
    if (state.weekDrafts && typeof state.weekDrafts === "object") {
        Object.keys(state.weekDrafts).forEach(week => {
            const grid = state.weekDrafts[week];
            for (let s = 0; s < (grid || []).length; s++) {
                for (let h = 0; h < (grid[s] || []).length; h++) {
                    for (let d = 0; d < (grid[s][h] || []).length; d++) {
                        const cell = grid[s][h][d];
                        if (Array.isArray(cell)) {
                            grid[s][h][d] = cell.map(p => p === editingPersonName ? newName : p);
                        } else if (cell === editingPersonName) {
                            grid[s][h][d] = [newName];
                        }
                    }
                }
            }
        });
    }
    // worklog
    state.workLog = (state.workLog || []).map(r => r.person === editingPersonName ? { ...r, person: newName } : r);
    // avatar mapping
    if (!state.peopleAvatars || typeof state.peopleAvatars !== "object") state.peopleAvatars = {};
    if (editingPersonName in state.peopleAvatars) {
        const existing = state.peopleAvatars[editingPersonName];
        delete state.peopleAvatars[editingPersonName];
        state.peopleAvatars[newName] = existing;
    }
    if (selAvatar) {
        state.peopleAvatars[newName] = selAvatar;
    } else {
        delete state.peopleAvatars[newName];
    }
    if (Array.isArray(state.absentPeople)) {
        state.absentPeople = state.absentPeople.map(p => p === editingPersonName ? newName : p);
    }
    editingPersonName = null;
    personModal?.classList.add("hidden");
    save();
    renderAll();
}

function ensureDateModal() {
    if (dateModal) return;
    dateModal = document.createElement("div");
    dateModal.className = "date-modal hidden";
    dateModal.innerHTML = `
    <div class="date-card">
      <div class="row">
        <input id="weekStartDate" type="date" class="inp" />
      </div>
      <div class="row">
        <button type="button" id="btnDateCancel">Cancel</button>
        <button type="button" id="btnDateApply" class="primary">Apply</button>
      </div>
    </div>
  `;
    document.body.appendChild(dateModal);
    dateInputEl = dateModal.querySelector("#weekStartDate");
    const btnCancel = dateModal.querySelector("#btnDateCancel");
    const btnApply = dateModal.querySelector("#btnDateApply");
    const hide = () => dateModal.classList.add("hidden");
    btnCancel?.addEventListener("click", hide);
    btnApply?.addEventListener("click", () => {
        const iso = dateInputEl?.value;
        if (iso) {
            state.weekStartISO = isoFromWeekInput(iso);
            state.assignments = loadWeekAssignments(state.weekStartISO);
            renderAll();
        }
        hide();
    });
    dateModal.addEventListener("click", (e) => {
        if (e.target === dateModal) hide();
    });
}

function openDateModal() {
    ensureDateModal();
    if (dateInputEl) dateInputEl.value = state.weekStartISO || isoToday();
    dateModal.classList.remove("hidden");
    dateInputEl?.focus();
}

function populateShiftCheckboxes(selected = []) {
    if (!stationShiftList) return;
    const picked = new Set((selected || []).map(x => x.trim()));
    const html = state.shifts.map(sh => {
        const checked = picked.size === 0 || picked.has(sh.id);
        return `<label class="shift-pill"><input type="checkbox" value="${sh.id}" ${checked ? "checked" : ""}/> ${sh.label}</label>`;
    }).join("");
    stationShiftList.innerHTML = html;
}

function getSelectedShiftIds() {
    if (!stationShiftList) return state.shifts.map(sh => sh.id);
    const boxes = Array.from(stationShiftList.querySelectorAll("input[type=checkbox]"));
    const selected = boxes.filter(b => b.checked).map(b => b.value).filter(Boolean);
    return selected.length ? selected : state.shifts.map(sh => sh.id);
}
