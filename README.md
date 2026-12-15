# Workforce Census

A simple, locally hosted Python web application tailored to the attached Workday census. The three screens cover data preparation, workforce metrics, and organizational insights and recommendations. All processing and persistence stay on the local machine. No API key, external analytics service, CDN, or internet connection is required after installing dependencies.

## Start

Use Python 3.10 or later. Extract the entire ZIP into a folder, open a terminal there, and run:

```bash
python -m venv .venv
```

Activate the virtual environment:

```bash
# macOS / Linux
source .venv/bin/activate

# Windows PowerShell
.venv\Scripts\Activate.ps1
```

Then install and start:

```bash
python -m pip install -r requirements.txt
python app.py
```

Open **http://127.0.0.1:8000** in your browser. Stop with Ctrl+C. To use another port, run `python app.py --port 8001`. The server binds to the local machine only.

If you downloaded only the Python script, install its three dependencies with `python -m pip install fastapi uvicorn openpyxl`, start it with `python app.py`, and upload the census in your browser.

## Operating procedure

1. In **Prepare data**, click **Use attached census** or upload an `.xlsx` or UTF-8 `.csv` file. Select a worksheet if the workbook contains several sheets. A failed upload leaves previous saved datasets intact.
2. Expand the field mappings. For this Workday template, **Company** becomes Business unit, **Work City** becomes Location, **Management Level** becomes Grade / management label, **Employee Type** identifies Regular versus Contract employees, and **File Date** is the reporting date. Names combine First Name and Last Name. Employee and manager identifiers remain text.
3. Review the top-level IDs. For the attached file, the CEO **E000008** is the sole root. Declare external manager IDs only when the relationship is intentional. Click **Apply mappings & validate** after changing mappings or settings.
4. Review exceptions. The sample has no functional role-category column, so its 50 records have an **Unclassified** role-category warning. Core manager/IC ratios use reporting relationships and remain calculable. Do not map Management Level as a functional job family. Optionally enter approved functional categories using bulk classification rules or record corrections.
5. Correct records by their **source data row**, numbered from 1 below the header. Change one mapped field at a time, or apply a reusable bulk classification mapping. Alternatively, explicitly exclude source rows. Excluding a manager does not reconnect reports and can create further blocking errors. The reconciliation accounts separately for retained, excluded, and exact-duplicate records.
6. Acknowledge unresolved warnings, confirm the root/external relationships, and click **Approve dataset**. Blocking errors prevent approval. Editing approved data creates a new draft version; previous approved versions remain accessible.
7. In **Metrics**, confirm employment statuses and contractor inclusion, choose Headcount or FTE for role ratios, and select grouping dimensions. Ctrl/Cmd selects multiple dimensions. Optional organizational filters select displayed employees. Click **Confirm population & calculate**. Configuration and population counts are saved with the run.
8. Review the metric table: each row includes **metric name, definition, calculation methodology, calculation output, and unit**. Compare groups, inspect managers and employees, and inspect full reporting chains. Graphs show span, enterprise-layer, and structural-role distributions.
9. In **Insights & recommendations**, adjust screens if needed and recalculate. Open any finding to see the observed result, configured screen, **referenced benchmark range, linked benchmark secondary/synthesis source, deviation, evidence, priority score, and rationale**.
10. Each finding includes four **mutually exclusive and collectively exhaustive decision options**. The partition is based on final outcomes: change total headcount; otherwise change manager/IC counts at fixed headcount; otherwise change reporting lines at fixed headcount and role counts; otherwise retain the structure. Every option has a description, pros, cons, rank, and rationale. The app proposes assessments; it does not change reporting lines or employee assignments.
11. Record a status, owner, review date, selected option, comment, and optional priority override. Save the review. Reviews belong to a particular run and persist after restarting. Recalculation creates a new run and does not silently carry decisions into a changed analysis.
12. Download the standardized data, exception log, audit JSON, metrics CSV, or Excel analysis report. The Excel report includes summary, dimension comparison, manager spans, employee layers, hierarchies, definitions, findings, MECE options, action tracker, benchmarks, and configuration. Select finding checkboxes for an insights subset export; the report's metrics still cover the saved analysis scope. Reopen saved versions and runs using their selectors.

## Calculation conventions

- **Structural manager:** an included employee with at least one direct report in the selected population. A title or source Management Level never determines this classification. An employee whose reports are all excluded is a structural IC in that run.
- **Manager span:** number of distinct included employees reporting directly to that manager. A manager's span includes their reports outside the manager's department or an organizational display filter. Indirect reports are excluded.
- **Average span:** sum of displayed managers' full-population direct-report counts divided by the number of displayed structural managers. Group averages are never averaged together.
- **FTE-weighted span:** sum of included direct-report FTE, averaged per displayed structural manager. Missing FTE makes the affected FTE-based output unavailable; missing FTE is never assumed to equal 1.
- **Enterprise layers:** construct the complete approved hierarchy before population and display filtering. Each root is layer 1; each internal report is one layer below its manager. Filters preserve this numbering.
- **Management-layer depth:** count structural managers from the selected population along the employee's full enterprise reporting path, including the employee if a manager. Excluded ancestors are retained in the path but do not count as population structural managers. Excluded-manager gaps are disclosed. A path with an external manager has unknown enterprise layers and management depth.
- **Role ratios:** recompute numerator and denominator from displayed employee counts or FTE. Zero denominators return N/A. Functional role categories remain separate from structural roles. Custom ratio categories cannot overlap.
- **Priority score:** `100 × [deviation_weight × min(1, relative_deviation) + (1 − deviation_weight) × affected_population_share]`. The default deviation weight is 0.6. Coverage uses the selected population before display filters. High is ≥65 and Medium is ≥35 by default. This ranks diagnostic magnitude, not feasibility or savings. Overlapping finding populations must not be added together.

The census is one snapshot. The app does not infer turnover, retention, productivity, demand, or confirmed financial savings from it.

## Expected results for the supplied file

| Metric | Default: Active, contractors included | All statuses, contractors included |
|---|---:|---:|
| Headcount | 46 | 50 |
| FTE | 44.0 | 47.5 |
| Structural managers | 19 | 20 |
| Structural individual contributors | 27 | 30 |
| Average headcount span | 45 / 19 = 2.368421 | 49 / 20 = 2.45 |
| Median span | 2 | 2 |
| Maximum direct span | 11 | 12 |
| Maximum enterprise layer in scope | 5 | 6 |
| Maximum population management depth | 4 | 5 |
| ICs per manager | 27 / 19 = 1.421053 | 30 / 20 = 1.5 |
| Narrow-span findings (<4) | 17 | 18 |
| Excess management-layer findings (>5) | 0 | 0 |
| Role-ratio findings (5–10, group minimum 5) | 4 | 5 |

Default grouping is Department. Ratio findings include the current enterprise view plus eligible groups. Switching off contractors leaves **43 active employees and 41.0 FTE**. Active excludes the two On Leave and two Terminated records. Terminated engineering ICs are on the deepest enterprise path, which explains the depth difference between default and all-status analyses.

## Benchmark references and interpretation

| Topic | Referenced range | Secondary / synthesis source | App screen and relevance |
|---|---|---|---|
| Direct spans | Player/coach 3–5; coach 6–7; supervisor 8–10; facilitator 11–15; coordinator 15+ | [FCMAT, Lynwood review, 16 Aug 2024, Table 2, printed p. 4 / PDF p. 17](https://www.fcmat.org/PublicationsReports/Lynwood%20Unified%20Final%20Report.pdf#page=17), summarizing [McKinsey's 21 Dec 2017 archetype framework](https://www.mckinsey.com/capabilities/people-and-organization/our-insights/how-to-identify-the-right-spans-of-control-for-your-organization) | The default minimum 4 comes from the attached requirements. It is not a published universal cutoff. Work archetypes must be validated. |
| Layers | Bain comparison: no more than 7 total layers; database average 8–9 | [Bain, Streamlining spans and layers, p. 1](https://media.bain.com/Images/Capability_Brief_Streamlining_spans_and_layers.pdf#page=1), historical consulting synthesis of 125+ global companies | The app's maximum 5 **management** layers is the requirements' illustrative rule. Management depth and total layers differ. The published comparison is not size-matched to a 50-person organization. |
| ICs per manager | 7–10, expert opinion | [TCU news summary, 17 Jan 2025, coverage quoting Joe Roh](https://www.tcu.edu/news/2025/horned-frogs-in-the-news-dec-16-31-2024.php) | The local screen is 5–10. Its lower bound is an illustrative requirement. This expert view is not an empirically validated target for the employer. [Gusto's 30 Jun 2025 research](https://gusto.com/resources/gusto-insights/managerial-flattening-2025) reports 2024 industry variation of 4.3–11.9 ICs per manager, illustrating contextual differences. |

References were checked on 14 December 2026. Source names, historical dates, URLs, applicability, and screening assumptions are embedded in the application for offline use. Links open only when the user chooses them. No reference is represented as a current universal organizational-design standard or an employer-specific target. Published ranges use headcount; FTE-based screens are local scenarios.

## Persistence, recovery, and troubleshooting

The app creates `local_data/workforce.sqlite3` next to the script. It stores original input bytes, mapped records, transformations, versions, analysis settings/results, profiles, and review decisions. To back up, stop the app and copy `local_data`. Restore it into the same location before restarting. Set `WORKFORCE_DATA_DIR` to another directory if needed. This is a single-analyst application using operating-system access controls; it does not provide user accounts or database encryption.

- **Address in use:** use `python app.py --port 8001`.
- **Missing module:** activate the virtual environment and rerun dependency installation.
- **Unreadable file:** save a fresh `.xlsx` or UTF-8 CSV; macros and `.xls` files are not accepted. Formula cells require a values-only source copy.
- **Missing mandatory mapping:** map Employee ID, Manager ID, Employment status, and Reporting date. Blank manager *values* are allowed only for confirmed roots.
- **Blocked approval:** correct duplicate/conflicting IDs, missing managers, self-reporting, cycles, invalid FTE, missing required values, or mixed census dates. Revalidate afterward.
- **N/A:** a denominator is zero, required FTE is missing, no rows are selected, or an external reporting boundary makes enterprise depth unknown.
- **No role-ratio finding:** groups smaller than the configured minimum or with no denominator are not screened. Core metric outputs still show N/A as appropriate.
- **Settings changed:** the previous results remain explicitly labeled with their saved configuration until a fresh calculation completes.
- **Delete data:** delete the selected version from Prepare data; its runs and reviews are removed. Other versions remain separately available.

## Scope of this simple implementation

This is an implemented MVP of the three analytical modules, not a claim that every project-management and enterprise requirement in the attachment is complete. `SCOPE.md` maps implemented behavior and remaining acceptance work. In particular, no signed-off requirements baseline, stakeholder UAT, manual-time study, 50% efficiency claim, production deployment, or 100,000-record performance certification is asserted. The project plan, change plan, risk plan, full literature review, status reports, final project report, and presentation mentioned in the attachment are separate project deliverables outside this coding request.

Run the deterministic checks with:

```bash
python -m pip install -r requirements-dev.txt
python -m unittest -v test_app.py
```

The calculation, persistence, API, and export checks were run with Python 3.12.16, FastAPI 0.141.1, Uvicorn 0.52.1, openpyxl 3.1.5, and httpx 0.28.1. Browser rendering could not be exercised in the authoring environment; a local visual smoke test remains part of user acceptance. The requirements allow compatible releases; use the recorded package versions if you need the same validation environment.
