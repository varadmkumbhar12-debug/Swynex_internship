"use strict";

/* =====================================================================
   Task 01 — Responsive Service Booking Pages (app.js)
   Swynex Web Development Internship · fictional practice project.

   All data below is SYNTHETIC practice data supplied with the task.
   Verbatim copies of the input files, embedded so the page works when
   opened directly from disk (no server, no network needed):

     PRACTICE_DATA   ← practice-data.xlsx, sheet "practice-data"
                       (24 records × 5 fields — the primary dataset)
     MOCK_INPUT      ← mock-input.json (cross-checked at runtime)
     DATA_DICTIONARY ← data-dictionary.xlsx, sheet "data-dictionary"
                       (field names, examples, units → validation rules)

   The Validation lab reproduces validation-template.xlsx
   (T01 normal · T02 missing/empty · T03 constraint violation, + T04
   full-dataset check) and exports CSV with the template's columns.
   ===================================================================== */

/* ------------------------- Embedded datasets ------------------------- */

const PRACTICE_DATA = [
  { service_id: "SERVICE-0001", name: "Sample A", duration_min: 84, price: 306, available_slot: "11:00" },
  { service_id: "SERVICE-0002", name: "Sample B", duration_min: 16, price: 374, available_slot: "11:00" },
  { service_id: "SERVICE-0003", name: "Sample C", duration_min: 19, price: 375, available_slot: "09:00" },
  { service_id: "SERVICE-0004", name: "Sample B", duration_min: 73, price: 117, available_slot: "15:30" },
  { service_id: "SERVICE-0005", name: "Sample C", duration_min: 29, price: 290, available_slot: "11:00" },
  { service_id: "SERVICE-0006", name: "Sample C", duration_min: 51, price: 125, available_slot: "11:00" },
  { service_id: "SERVICE-0007", name: "Sample C", duration_min: 78, price: 321, available_slot: "11:00" },
  { service_id: "SERVICE-0008", name: "Sample C", duration_min: 61, price: 246, available_slot: "11:00" },
  { service_id: "SERVICE-0009", name: "Sample A", duration_min: 81, price: 101, available_slot: "11:00" },
  { service_id: "SERVICE-0010", name: "Sample B", duration_min: 54, price: 185, available_slot: "15:30" },
  { service_id: "SERVICE-0011", name: "Sample C", duration_min: 22, price: 166, available_slot: "15:30" },
  { service_id: "SERVICE-0012", name: "Sample C", duration_min: 24, price: 400, available_slot: "11:00" },
  { service_id: "SERVICE-0013", name: "Sample C", duration_min: 85, price: 433, available_slot: "09:00" },
  { service_id: "SERVICE-0014", name: "Sample B", duration_min: 73, price: 132, available_slot: "11:00" },
  { service_id: "SERVICE-0015", name: "Sample C", duration_min: 65, price: 233, available_slot: "09:00" },
  { service_id: "SERVICE-0016", name: "Sample C", duration_min: 41, price: 122, available_slot: "15:30" },
  { service_id: "SERVICE-0017", name: "Sample C", duration_min: 74, price: 138, available_slot: "11:00" },
  { service_id: "SERVICE-0018", name: "Sample A", duration_min: 18, price: 401, available_slot: "15:30" },
  { service_id: "SERVICE-0019", name: "Sample B", duration_min: 66, price: 81,  available_slot: "15:30" },
  { service_id: "SERVICE-0020", name: "Sample A", duration_min: 58, price: 174, available_slot: "15:30" },
  { service_id: "SERVICE-0021", name: "Sample C", duration_min: 70, price: 342, available_slot: "15:30" },
  { service_id: "SERVICE-0022", name: "Sample A", duration_min: 33, price: 380, available_slot: "11:00" },
  { service_id: "SERVICE-0023", name: "Sample B", duration_min: 25, price: 281, available_slot: "09:00" },
  { service_id: "SERVICE-0024", name: "Sample A", duration_min: 45, price: 207, available_slot: "15:30" },
];

const MOCK_INPUT = [
  { service_id: "SERVICE-0001", name: "Sample A", duration_min: 84, price: 306, available_slot: "11:00" },
  { service_id: "SERVICE-0002", name: "Sample B", duration_min: 16, price: 374, available_slot: "11:00" },
  { service_id: "SERVICE-0003", name: "Sample C", duration_min: 19, price: 375, available_slot: "09:00" },
  { service_id: "SERVICE-0004", name: "Sample B", duration_min: 73, price: 117, available_slot: "15:30" },
  { service_id: "SERVICE-0005", name: "Sample C", duration_min: 29, price: 290, available_slot: "11:00" },
  { service_id: "SERVICE-0006", name: "Sample C", duration_min: 51, price: 125, available_slot: "11:00" },
  { service_id: "SERVICE-0007", name: "Sample C", duration_min: 78, price: 321, available_slot: "11:00" },
  { service_id: "SERVICE-0008", name: "Sample C", duration_min: 61, price: 246, available_slot: "11:00" },
  { service_id: "SERVICE-0009", name: "Sample A", duration_min: 81, price: 101, available_slot: "11:00" },
  { service_id: "SERVICE-0010", name: "Sample B", duration_min: 54, price: 185, available_slot: "15:30" },
  { service_id: "SERVICE-0011", name: "Sample C", duration_min: 22, price: 166, available_slot: "15:30" },
  { service_id: "SERVICE-0012", name: "Sample C", duration_min: 24, price: 400, available_slot: "11:00" },
  { service_id: "SERVICE-0013", name: "Sample C", duration_min: 85, price: 433, available_slot: "09:00" },
  { service_id: "SERVICE-0014", name: "Sample B", duration_min: 73, price: 132, available_slot: "11:00" },
  { service_id: "SERVICE-0015", name: "Sample C", duration_min: 65, price: 233, available_slot: "09:00" },
  { service_id: "SERVICE-0016", name: "Sample C", duration_min: 41, price: 122, available_slot: "15:30" },
  { service_id: "SERVICE-0017", name: "Sample C", duration_min: 74, price: 138, available_slot: "11:00" },
  { service_id: "SERVICE-0018", name: "Sample A", duration_min: 18, price: 401, available_slot: "15:30" },
  { service_id: "SERVICE-0019", name: "Sample B", duration_min: 66, price: 81,  available_slot: "15:30" },
  { service_id: "SERVICE-0020", name: "Sample A", duration_min: 58, price: 174, available_slot: "15:30" },
  { service_id: "SERVICE-0021", name: "Sample C", duration_min: 70, price: 342, available_slot: "15:30" },
  { service_id: "SERVICE-0022", name: "Sample A", duration_min: 33, price: 380, available_slot: "11:00" },
  { service_id: "SERVICE-0023", name: "Sample B", duration_min: 25, price: 281, available_slot: "09:00" },
  { service_id: "SERVICE-0024", name: "Sample A", duration_min: 45, price: 207, available_slot: "15:30" },
];

const DATA_DICTIONARY = [
  {
    field: "service_id", example: "SERVICE-0001",
    meaning: "Synthetic identifier; preserve as text",
    rule: "Must be a non-empty string. Kept exactly as supplied — never converted to a number.",
  },
  {
    field: "name", example: "Sample A",
    meaning: "Name; fictional practice value",
    rule: "Must be a non-empty string. Displayed as supplied; no invented descriptions.",
  },
  {
    field: "duration_min", example: 84,
    meaning: "Duration in minutes; fictional practice value",
    rule: "Must be an integer > 0 (unit: minutes). Shown as “N min”.",
  },
  {
    field: "price", example: 306,
    meaning: "Price; fictional practice value (currency not specified in source)",
    rule: "Must be a finite number ≥ 0. Displayed with ₹ as a documented presentation assumption only.",
  },
  {
    field: "available_slot", example: "11:00",
    meaning: "Available slot; fictional practice value",
    rule: "Must match 24-hour “HH:MM” (00:00–23:59). Shown as supplied.",
  },
];

/* --------------------- Documented validation rules --------------------- */

const REQUIRED_FIELDS = ["service_id", "name", "duration_min", "price", "available_slot"];
const SLOT_RE = /^([01]\d|2[0-3]):[0-5]\d$/;

function isFilled(v) {
  if (v === null || v === undefined) return false;
  if (typeof v === "string") return v.trim() !== "";
  return true;
}

/**
 * Validates one record against the documented rules derived from
 * data-dictionary.xlsx. Missing values are reported, never silently filled.
 */
function validateRecord(rec) {
  const errors = [];
  if (!rec || typeof rec !== "object" || Array.isArray(rec)) {
    return { valid: false, errors: ["Record is not a plain object."] };
  }

  for (const f of REQUIRED_FIELDS) {
    if (!isFilled(rec[f])) errors.push(`Field "${f}" is missing or empty.`);
  }

  if (isFilled(rec.service_id) && typeof rec.service_id !== "string") {
    errors.push(`service_id must be preserved as text (got ${typeof rec.service_id}).`);
  }
  if (isFilled(rec.duration_min)) {
    const d = rec.duration_min;
    if (typeof d !== "number" || !Number.isInteger(d) || d <= 0) {
      errors.push(`duration_min must be a positive integer in minutes (got ${JSON.stringify(d)}).`);
    }
  }
  if (isFilled(rec.price)) {
    const p = rec.price;
    if (typeof p !== "number" || !Number.isFinite(p) || p < 0) {
      errors.push(`price must be a finite number ≥ 0 (got ${JSON.stringify(p)}).`);
    }
  }
  if (isFilled(rec.available_slot)) {
    const s = rec.available_slot;
    if (typeof s !== "string" || !SLOT_RE.test(s)) {
      errors.push(`available_slot must be 24-hour "HH:MM" (got ${JSON.stringify(s)}).`);
    }
  }

  const extra = Object.keys(rec).filter((k) => !REQUIRED_FIELDS.includes(k));
  if (extra.length) errors.push(`Unexpected field(s) not in the data dictionary: ${extra.join(", ")}.`);

  return { valid: errors.length === 0, errors };
}

function validateDataset(records) {
  return records.map((rec, i) => ({
    index: i,
    id: rec && rec.service_id,
    ...validateRecord(rec),
  }));
}

/** Cross-checks practice-data.xlsx records against mock-input.json. */
function crossCheckDatasets(practice, mock) {
  const result = { practiceCount: practice.length, mockCount: mock.length, identical: 0, differences: [] };
  const mockById = new Map(mock.map((r) => [r.service_id, r]));
  for (const p of practice) {
    const m = mockById.get(p.service_id);
    if (!m) { result.differences.push(`${p.service_id}: missing from mock-input`); continue; }
    const diffs = REQUIRED_FIELDS.filter((f) => p[f] !== m[f]);
    if (diffs.length) result.differences.push(`${p.service_id}: differs in ${diffs.join(", ")}`);
    else result.identical++;
  }
  const onlyInMock = mock
    .filter((m) => !practice.some((p) => p.service_id === m.service_id))
    .map((m) => m.service_id);
  if (onlyInMock.length) result.differences.push("Only in mock-input: " + onlyInMock.join(", "));
  return result;
}

/* ------------------------------ DOM setup ------------------------------ */

const $ = (sel) => document.querySelector(sel);

const els = {
  grid: $("#service-grid"),
  emptyState: $("#empty-state"),
  resultCount: $("#result-count"),
  q: $("#q"),
  filterName: $("#filter-name"),
  filterSlot: $("#filter-slot"),
  sortBy: $("#sort-by"),
  filterForm: $("#filter-form"),
  dictBody: $("#dictionary-body"),
  datasetStats: $("#dataset-stats"),
  integrity: $("#integrity-status"),
  statRecords: $("#stat-records"),
  statCrosscheck: $("#stat-crosscheck"),
  statRules: $("#stat-rules"),
  validationBody: $("#validation-body"),
  runValidations: $("#run-validations"),
  exportCsv: $("#export-csv"),
  dialog: $("#booking-dialog"),
  dialogClose: $("#dialog-close"),
  dialogCancel: $("#dialog-cancel"),
  dlgName: $("#dlg-name"),
  dlgId: $("#dlg-id"),
  dlgDuration: $("#dlg-duration"),
  dlgPrice: $("#dlg-price"),
  dlgSlot: $("#dlg-slot"),
  bookingForm: $("#booking-form"),
  bkName: $("#bk-name"),
  bkNameErr: $("#bk-name-err"),
  bkEmail: $("#bk-email"),
  bkEmailErr: $("#bk-email-err"),
  bookingSuccess: $("#booking-success"),
  successText: $("#success-text"),
  successClose: $("#success-close"),
};

/* --------------------------- Catalog state ----------------------------- */

const state = { query: "", name: "all", slot: "all", sort: "id-asc" };

const SORTERS = {
  "id-asc": (a, b) => a.service_id.localeCompare(b.service_id),
  "duration-asc": (a, b) => a.duration_min - b.duration_min,
  "duration-desc": (a, b) => b.duration_min - a.duration_min,
  "price-asc": (a, b) => a.price - b.price,
  "price-desc": (a, b) => b.price - a.price,
};

function visibleRecords() {
  const q = state.query.trim().toLowerCase();
  return PRACTICE_DATA.filter((r) => {
    if (q && !r.name.toLowerCase().includes(q) && !r.service_id.toLowerCase().includes(q)) return false;
    if (state.name !== "all" && r.name !== state.name) return false;
    if (state.slot !== "all" && r.available_slot !== state.slot) return false;
    return true;
  }).sort(SORTERS[state.sort]);
}

function buildCard(rec) {
  const li = document.createElement("li");
  li.className = "card";

  const top = document.createElement("div");
  top.className = "card-top";
  const h3 = document.createElement("h3");
  h3.textContent = rec.name;
  const idChip = document.createElement("span");
  idChip.className = "chip";
  idChip.textContent = rec.service_id;
  top.append(h3, idChip);

  const dl = document.createElement("dl");
  dl.className = "card-meta";
  const meta = [
    ["Duration", `${rec.duration_min} min`],
    ["Price", `₹${rec.price}`],
    ["Slot", rec.available_slot],
  ];
  for (const [label, value] of meta) {
    const wrap = document.createElement("div");
    const dt = document.createElement("dt");
    dt.textContent = label;
    const dd = document.createElement("dd");
    dd.textContent = value;
    wrap.append(dt, dd);
    dl.append(wrap);
  }

  const btn = document.createElement("button");
  btn.type = "button";
  btn.className = "btn";
  btn.dataset.serviceId = rec.service_id;
  btn.append(document.createTextNode("View & book"));
  // Accessible name includes the visible text (label-content-name-mismatch safe)
  const sr = document.createElement("span");
  sr.className = "visually-hidden";
  sr.textContent = ` for ${rec.name}, ${rec.service_id}`;
  btn.append(sr);

  li.append(top, dl, btn);
  return li;
}

function renderCatalog() {
  const records = visibleRecords();
  els.grid.replaceChildren(...records.map(buildCard));
  els.emptyState.hidden = records.length !== 0;
  els.resultCount.textContent =
    `Showing ${records.length} of ${PRACTICE_DATA.length} services` +
    (records.length === PRACTICE_DATA.length ? "" : " (filtered)");
}

function populateFilters() {
  const names = [...new Set(PRACTICE_DATA.map((r) => r.name))].sort();
  const slots = [...new Set(PRACTICE_DATA.map((r) => r.available_slot))].sort();
  for (const n of names) {
    const opt = document.createElement("option");
    opt.value = n; opt.textContent = n;
    els.filterName.append(opt);
  }
  for (const s of slots) {
    const opt = document.createElement("option");
    opt.value = s; opt.textContent = s;
    els.filterSlot.append(opt);
  }
}

/* ------------------------- Data & integrity UI ------------------------- */

function renderDictionary() {
  const rows = DATA_DICTIONARY.map((d) => {
    const tr = document.createElement("tr");
    const cells = [d.field, String(d.example), d.meaning, d.rule];
    for (const text of cells) {
      const td = document.createElement("td");
      if (text === d.field) {
        const code = document.createElement("code");
        code.textContent = d.field;
        td.append(code);
      } else {
        td.textContent = text;
      }
      tr.append(td);
    }
    return tr;
  });
  els.dictBody.replaceChildren(...rows);
}

function renderStats() {
  const prices = PRACTICE_DATA.map((r) => r.price);
  const durs = PRACTICE_DATA.map((r) => r.duration_min);
  const names = new Set(PRACTICE_DATA.map((r) => r.name));
  const slots = new Set(PRACTICE_DATA.map((r) => r.available_slot));
  const stats = [
    `${PRACTICE_DATA.length} records`,
    `${REQUIRED_FIELDS.length} fields`,
    `${names.size} names (${[...names].sort().join(", ")})`,
    `${slots.size} slots (${[...slots].sort().join(", ")})`,
    `price ${Math.min(...prices)}–${Math.max(...prices)}`,
    `duration ${Math.min(...durs)}–${Math.max(...durs)} min`,
  ];
  els.datasetStats.replaceChildren(
    ...stats.map((s) => {
      const li = document.createElement("li");
      li.className = "chip";
      li.textContent = s;
      return li;
    })
  );
}

function renderIntegrity(check, dictFieldsOk) {
  const ok = check.differences.length === 0 &&
    check.identical === check.practiceCount &&
    check.practiceCount === check.mockCount && dictFieldsOk;
  els.integrity.textContent = ok
    ? `✔ practice-data.xlsx ↔ mock-input.json: ${check.identical}/${check.practiceCount} records identical; ` +
      `data-dictionary fields match the dataset columns exactly. No differences found.`
    : `✖ Input mismatch — ${check.differences.length} difference(s): ` +
      (check.differences.join("; ") || "dictionary fields do not match dataset columns") +
      (dictFieldsOk ? "" : "; dictionary field list differs from dataset columns");
  els.integrity.classList.toggle("ok", ok);
  els.integrity.classList.toggle("err", !ok);
  return ok;
}

function renderHeroChips(check) {
  els.statRecords.textContent = `${PRACTICE_DATA.length} synthetic records loaded`;
  els.statRecords.classList.add("ok");
  els.statCrosscheck.textContent =
    `practice ↔ mock cross-check: ${check.identical}/${check.practiceCount} identical`;
  els.statCrosscheck.classList.toggle("ok", check.differences.length === 0 && check.identical === check.practiceCount);
  els.statRules.textContent = `${DATA_DICTIONARY.length} dictionary rules enforced`;
  els.statRules.classList.add("ok");
}

/* ---------------------------- Booking dialog --------------------------- */

let currentService = null;

function openBookingDialog(rec) {
  currentService = rec;
  els.dlgName.textContent = rec.name;
  els.dlgId.textContent = rec.service_id;
  els.dlgDuration.textContent = `${rec.duration_min} min`;
  els.dlgPrice.textContent = `₹${rec.price}`;
  els.dlgSlot.textContent = rec.available_slot;
  els.bookingForm.reset();
  els.bookingForm.hidden = false;
  els.bookingSuccess.hidden = true;
  setFieldError(els.bkName, els.bkNameErr, "");
  setFieldError(els.bkEmail, els.bkEmailErr, "");
  els.dialog.showModal();
}

function setFieldError(input, errEl, message) {
  if (message) {
    errEl.textContent = message;
    errEl.hidden = false;
    input.setAttribute("aria-invalid", "true");
  } else {
    errEl.textContent = "";
    errEl.hidden = true;
    input.removeAttribute("aria-invalid");
  }
}

function handleBookingSubmit(event) {
  event.preventDefault();
  let ok = true;

  const name = els.bkName.value.trim();
  if (name.length < 2) {
    setFieldError(els.bkName, els.bkNameErr, "Please enter a name (at least 2 characters).");
    ok = false;
  } else {
    setFieldError(els.bkName, els.bkNameErr, "");
  }

  const email = els.bkEmail.value.trim();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
    setFieldError(els.bkEmail, els.bkEmailErr, "Please enter a valid email address (e.g. someone@example.com).");
    ok = false;
  } else {
    setFieldError(els.bkEmail, els.bkEmailErr, "");
  }

  if (!ok || !currentService) return;

  els.bookingForm.hidden = true;
  els.bookingSuccess.hidden = false;
  els.successText.textContent =
    `Demo only — “${currentService.name}” (${currentService.service_id}) at slot ` +
    `${currentService.available_slot} would be reserved for “${name}”. ` +
    `No real appointment was created and nothing was sent or stored.`;
  els.successClose.focus();
}

/* ----------------------------- Validation lab --------------------------- */

const VALIDATION_CASES = [
  {
    id: "T01",
    name: "Normal input",
    input: PRACTICE_DATA[0],
    inputLabel: "SERVICE-0001 (verbatim from practice-data.xlsx)",
    expected:
      "Record passes all documented rules: all 5 fields present and non-empty, " +
      "duration_min is a positive integer, price is a finite number ≥ 0, " +
      "available_slot is 24-hour HH:MM, service_id is text. Catalog loads and the record is bookable.",
    run() {
      const res = validateRecord(this.input);
      const pass = res.valid === true;
      return {
        observed: res.valid
          ? "valid = true; errors = []"
          : `valid = false; ${res.errors.length} error(s): ${res.errors.join(" | ")}`,
        pass,
        evidence: `validateRecord(${this.inputLabel}) → ${JSON.stringify(res)} — run at ${new Date().toISOString()}; also logged to console under [Task01 Validation].`,
      };
    },
  },
  {
    id: "T02",
    name: "Missing or empty input",
    input: { service_id: "SERVICE-0002", name: "", duration_min: 16, price: 374, available_slot: "" },
    inputLabel: "SERVICE-0002 with name and available_slot emptied (probe record)",
    expected:
      "Record is rejected: name and available_slot are flagged as missing/empty; " +
      "values are NOT silently filled; errors are listed and the record is excluded from the catalog.",
    run() {
      const res = validateRecord(this.input);
      const pass =
        res.valid === false &&
        res.errors.some((e) => e.includes('"name"')) &&
        res.errors.some((e) => e.includes('"available_slot"'));
      return {
        observed: res.valid
          ? "valid = true (unexpected)"
          : `valid = false; ${res.errors.length} error(s): ${res.errors.join(" | ")}`,
        pass,
        evidence: `validateRecord(${this.inputLabel}) → ${JSON.stringify(res)} — run at ${new Date().toISOString()}; also logged to console under [Task01 Validation].`,
      };
    },
  },
  {
    id: "T03",
    name: "Constraint violation",
    input: { service_id: 99999, name: "Broken Service", duration_min: -10, price: -5, available_slot: "25:00" },
    inputLabel: "constraint-violation probe (numeric ID, negative duration & price, slot “25:00”)",
    expected:
      "Record is rejected with specific errors: service_id is not text, duration_min is not a " +
      "positive integer, price is negative, available_slot is not valid 24-hour HH:MM.",
    run() {
      const res = validateRecord(this.input);
      const pass =
        res.valid === false &&
        res.errors.some((e) => e.includes("service_id")) &&
        res.errors.some((e) => e.includes("duration_min")) &&
        res.errors.some((e) => e.includes("price")) &&
        res.errors.some((e) => e.includes("available_slot"));
      return {
        observed: res.valid
          ? "valid = true (unexpected)"
          : `valid = false; ${res.errors.length} error(s): ${res.errors.join(" | ")}`,
        pass,
        evidence: `validateRecord(${this.inputLabel}) → ${JSON.stringify(res)} — run at ${new Date().toISOString()}; also logged to console under [Task01 Validation].`,
      };
    },
  },
  {
    id: "T04",
    name: "Full supplied dataset (bonus case)",
    input: null,
    inputLabel: "all 24 records of practice-data.xlsx + cross-check vs mock-input.json",
    expected:
      "All 24 records pass validation; the cross-check against mock-input.json reports " +
      "24/24 identical records and 0 differences; dictionary fields match dataset columns.",
    run() {
      const results = validateDataset(PRACTICE_DATA);
      const validCount = results.filter((r) => r.valid).length;
      const check = crossCheckDatasets(PRACTICE_DATA, MOCK_INPUT);
      const dictOk =
        DATA_DICTIONARY.map((d) => d.field).join(",") === REQUIRED_FIELDS.join(",");
      const pass =
        validCount === PRACTICE_DATA.length &&
        check.identical === check.practiceCount &&
        check.differences.length === 0 &&
        dictOk;
      const observed =
        `${validCount}/${PRACTICE_DATA.length} records valid; cross-check practice ↔ mock: ` +
        `${check.identical}/${check.practiceCount} identical, ${check.differences.length} difference(s); ` +
        `dictionary fields ${dictOk ? "match" : "DO NOT match"} dataset columns.`;
      return {
        observed,
        pass,
        evidence:
          `validateDataset() + crossCheckDatasets() at ${new Date().toISOString()}; ` +
          `failures: ${JSON.stringify(results.filter((r) => !r.valid).map((r) => ({ id: r.id, errors: r.errors })))} — ` +
          `also logged to console under [Task01 Validation].`,
      };
    },
  },
];

let lastValidationRows = null;

function runAllValidations() {
  const rows = VALIDATION_CASES.map((c) => {
    const out = c.run();
    return { test_id: c.id, test_case: c.name, expected: c.expected, ...out };
  });

  els.validationBody.replaceChildren(
    ...rows.map((row) => {
      const tr = document.createElement("tr");
      const tdId = document.createElement("td");
      tdId.textContent = row.test_id;
      const tdCase = document.createElement("td");
      tdCase.textContent = row.test_case;
      const tdExp = document.createElement("td");
      tdExp.textContent = row.expected;
      const tdObs = document.createElement("td");
      tdObs.textContent = row.observed;
      const tdPf = document.createElement("td");
      const badge = document.createElement("span");
      badge.className = row.pass ? "pass" : "fail";
      badge.textContent = row.pass ? "PASS" : "FAIL";
      tdPf.append(badge);
      const tdEv = document.createElement("td");
      tdEv.textContent = row.evidence;
      tr.append(tdId, tdCase, tdExp, tdObs, tdPf, tdEv);
      return tr;
    })
  );

  lastValidationRows = rows;
  els.exportCsv.disabled = false;

  console.group("[Task01 Validation] results");
  for (const row of rows) {
    console.log(`${row.test_id} ${row.test_case}: ${row.pass ? "PASS" : "FAIL"} — ${row.observed}`);
    console.log("  evidence:", row.evidence);
  }
  console.groupEnd();
}

function exportCsv() {
  if (!lastValidationRows) return;
  const header = ["test_id", "test_case", "expected", "observed", "pass_fail", "evidence"];
  const quote = (v) => `"${String(v).replace(/"/g, '""')}"`;
  const lines = [
    header.map(quote).join(","),
    ...lastValidationRows.map((r) =>
      [r.test_id, r.test_case, r.expected, r.observed, r.pass ? "PASS" : "FAIL", r.evidence]
        .map(quote)
        .join(",")
    ),
  ];
  const blob = new Blob(["\uFEFF" + lines.join("\r\n")], { type: "text/csv;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = "validation-results.csv";
  document.body.append(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}

/* ------------------------------- Events -------------------------------- */

function wireEvents() {
  els.q.addEventListener("input", () => { state.query = els.q.value; renderCatalog(); });
  els.filterName.addEventListener("change", () => { state.name = els.filterName.value; renderCatalog(); });
  els.filterSlot.addEventListener("change", () => { state.slot = els.filterSlot.value; renderCatalog(); });
  els.sortBy.addEventListener("change", () => { state.sort = els.sortBy.value; renderCatalog(); });
  els.filterForm.addEventListener("reset", () => {
    // reset fires before values clear; restore defaults on next tick
    setTimeout(() => {
      state.query = ""; state.name = "all"; state.slot = "all"; state.sort = "id-asc";
      els.sortBy.value = "id-asc";
      renderCatalog();
    }, 0);
  });

  els.grid.addEventListener("click", (e) => {
    const btn = e.target.closest("button[data-service-id]");
    if (!btn) return;
    const rec = PRACTICE_DATA.find((r) => r.service_id === btn.dataset.serviceId);
    if (rec) openBookingDialog(rec);
  });

  els.dialogClose.addEventListener("click", () => els.dialog.close());
  els.dialogCancel.addEventListener("click", () => els.dialog.close());
  els.successClose.addEventListener("click", () => els.dialog.close());
  els.bookingForm.addEventListener("submit", handleBookingSubmit);
  els.bkName.addEventListener("input", () => setFieldError(els.bkName, els.bkNameErr, ""));
  els.bkEmail.addEventListener("input", () => setFieldError(els.bkEmail, els.bkEmailErr, ""));

  els.runValidations.addEventListener("click", runAllValidations);
  els.exportCsv.addEventListener("click", exportCsv);
}

/* -------------------------------- Init ---------------------------------- */

function init() {
  const dictOk = DATA_DICTIONARY.map((d) => d.field).join(",") === REQUIRED_FIELDS.join(",");
  const check = crossCheckDatasets(PRACTICE_DATA, MOCK_INPUT);

  populateFilters();
  renderDictionary();
  renderStats();
  renderIntegrity(check, dictOk);
  renderHeroChips(check);
  renderCatalog();
  wireEvents();
  runAllValidations(); // evidence visible immediately on load

  console.info(
    "[Task01] Loaded %d practice records; cross-check identical: %d/%d; dictionary fields match: %s",
    PRACTICE_DATA.length, check.identical, check.practiceCount, dictOk
  );
}

document.addEventListener("DOMContentLoaded", init);