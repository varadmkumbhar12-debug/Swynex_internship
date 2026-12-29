# Task 01 — Responsive Service Booking Pages

Swynex Web Development Internship · project-based learning · **fictional practice case** (not a real client engagement).

## What this is
A responsive, accessible front-end catalogue for a simulated service-booking site, built from the
supplied synthetic inputs. It has **no backend**: no accounts, API, payments, or real bookings.

## Files (output)
| File | Role |
|---|---|
| `index.html` | Page structure: catalog, data dictionary, validation lab, demo booking dialog |
| `styles.css` | Mobile-first responsive layout, focus states, reduced-motion support |
| `app.js` | Embedded datasets, validation rules, search/filter/sort, dialog, validation lab + CSV export |
| `README.md` | This report |

## Input files → how each is used
| Input | Used as |
|---|---|
| `practice-data.xlsx` | Primary dataset — 24 records × 5 fields, embedded verbatim as `PRACTICE_DATA` in `app.js` |
| `mock-input.json` | Embedded as `MOCK_INPUT`; cross-checked against the practice data at runtime (integrity panel) |
| `data-dictionary.xlsx` | Field names/examples/units → dictionary table on the page + the runtime validation rules |
| `validation-template.xlsx` | Test structure T01–T03 → Validation lab; CSV export uses the template's exact columns |

## Tools & setup
- Plain HTML/CSS/JS — no frameworks, no build step, no network access required.
- **Run:** double-click `index.html` (data is embedded, so `file://` works). Optionally serve the
  folder: `python -m http.server 8000` → http://localhost:8000.
- Browser: any modern browser (Chrome/Edge/Firefox). The booking dialog uses the native `<dialog>` element.

## Features
- Responsive catalog grid (mobile → tablet → desktop), search by name/ID, filters (name, slot),
  sorting (ID, duration, price), live result count.
- Demo booking dialog per service with client-side form validation; clearly labeled as a simulation.
- Accessibility: semantic landmarks, skip link, labeled controls, keyboard-operable dialog
  (native focus management + Esc), visible focus styles, `aria-live` status updates,
  `prefers-reduced-motion` support.

## Validation (see Validation lab section on the page)
Same logic (`validateRecord()`) guards the catalog and the lab. Cases follow `validation-template.xlsx`:
- **T01 Normal input** — `SERVICE-0001` verbatim → expected: passes all rules. Observed/Pass-Fail shown live.
- **T02 Missing or empty input** — probe record with `name` and `available_slot` emptied → expected: rejected, no silent fill.
- **T03 Constraint violation** — probe with numeric ID, negative duration & price, slot `25:00` → expected: 4 specific errors.
- **T04 (bonus)** — full dataset: 24/24 valid + practice ↔ mock cross-check 24/24 identical.

Evidence: on-page table (expected vs observed vs pass/fail), browser console (`[Task01 Validation]`),
and **Export evidence (CSV)** which downloads `validation-results.csv` with the template's columns
(`test_id, test_case, expected, observed, pass_fail, evidence`) for filling `validation-template.xlsx`.

## Assumptions & limitations
1. All values are synthetic; names `Sample A/B/C` are kept as supplied (no invented descriptions).
2. The source dictionary defines **no currency**; prices are displayed with ₹ purely as a documented
   presentation assumption for the demo — raw values are unchanged.
3. Rules enforced: all 5 fields present/non-empty; `service_id` non-empty text (never converted);
   `duration_min` positive integer (minutes); `price` finite ≥ 0; `available_slot` 24-hour `HH:MM`.
4. Missing values are never silently filled; invalid records are reported, not repaired.
5. The booking dialog is local-only: nothing entered is transmitted or stored; no real appointment.
6. No server, authentication, payments, calendar integration, or real availability checking.

## Original-to-output workflow
1. Kept all supplied inputs unchanged; read the data dictionary and compared the 24-row workbook with `mock-input.json`.
2. Embedded both datasets verbatim in `app.js` (identical field names, values, ID text, units).
3. Derived validation rules from the dictionary; built catalog, filters, dialog, and validation lab on top.
4. Ran the normal / empty-input / constraint-violation cases (plus full-dataset check) and recorded
   expected vs observed results with evidence on the page, in the console, and via CSV export.

## Hygiene
No passwords, API keys, real student/customer records, or confidential data anywhere. Sample data is
labeled synthetic on the page itself.