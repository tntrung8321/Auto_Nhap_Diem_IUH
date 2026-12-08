# Rebuild Spec: Grading with Antigravity Agents

This spec is for Antigravity to improve **IUH Writing AI Suite**. It is based on an interview with the teacher who uses the app (December 2026). Read the whole file before changing code.

Current code: `src/app_gui.py` (GUI + grading), `src/auto_iuh.py`, tests in `src/test_auto_iuh.py`, marking rules in `MARKING_RULES_CAMBRIDGE_CUOI_KI.md`, project history in `PROJECT_MEMORY.md`.

---

## 0. URGENT: Oxford midterm next week (do this first)

The teacher must mark a **new Oxford midterm writing test (AVCB) in the week of 14 December 2026**. It has never been marked before: there are no gold-standard examples and no calibrated rubric. **Only the work in this section must be finished before then.** Everything else in this spec comes after.

**About the test:**
- Same shape as the Cambridge tests: Part 1 + Part 2, criteria `c`/`o`/`g`/`v` each 0–5, same score formula, same Moodle collection and Excel/Moodle upload.
- **Part 1: describe a picture.** The grader must see the picture for each prompt code.
- **Part 2: describe a person, guided by hint questions.** Content is judged on whether every hint question is answered.
- Rule profile: `OXFORD_GIUA_KI` (already exists in `MARKING_RULE_PROFILES` in `src/app_gui.py`). Draft rules: **`MARKING_RULES_OXFORD_GIUA_KI.md`** (repo root). Items marked **⚠️ GV XÁC NHẬN** must be confirmed by the teacher before grading. Keep the version tag line exactly as it is, or the app will overwrite the file with its default template (`load_marking_rules()` checks for it).

**Minimum work, in this order:**

1. **Back up first.** Keep a copy of the current `IUH_Writing_AI_Suite.exe` (e.g. `IUH_Writing_AI_Suite_backup_v11.exe`) and record the current commit hash in `PROJECT_MEMORY.md`, so the old API grading can be restored if Antigravity is unavailable during marking.
2. **Delete in-app API grading** (teacher's decision, see section 4).
3. **Store AI and teacher scores separately** (section 2.4, P7). Needed now so this first Oxford class becomes data for improving the rubric later.
4. **Export job file** (section 2.2) with two additions for Oxford:
   - **Part 1 pictures:** for each Part 1 prompt code, the job file references a picture file, e.g. `"picture": "pictures/<prompt_code>.png"` inside the class folder. The app asks the teacher to pick the picture file per prompt code if it is missing (pictures may not come from Moodle automatically).
   - **Part 2 hint questions:** stored per prompt code as a list, e.g. `"hint_questions": ["Who is he/she?", "What does he/she look like?", ...]`, extracted from the prompt text (the teacher can correct them before export).
5. **`/grade-class` workflow + `src/validate_ai_grades.py` + import** (sections 2.3, 2.4, 3). For Part 1 the grader **must open the picture** and only count details that are really in it. Range hints (e.g. `3-4`) are especially important on this first, uncalibrated test.
6. **Review screen:** show ranges and sort uncertain essays first (section 2.4). Other UI work can wait.

**Calibration on day one (teacher workflow, write it into the `/grade-class` workflow instructions):**
1. Before grading a whole class, the teacher hand-grades **about 10 essays per part**, picked to cover strong, average and weak essays, with a short reason for each.
2. These become the first examples in `grading_examples/examples_by_prompt_code.json` for the Oxford prompt codes.
3. Antigravity grades those same 10 first; compare with the teacher's scores. If many differ, fix the draft rules with the teacher **before** grading the rest of the class.

**Not needed before the test:** accuracy report UI (the stored AI vs teacher scores are enough for now), automatic example suggestions, `/suggest-rubric-fixes`, other UI polish, Cambridge rubric rule IDs.

---

## 1. Problems found in the interview

| # | Problem | Evidence |
|---|---|---|
| P1 | The teacher corrects **30–60% of essays** in a typical class. | Interview |
| P2 | Most corrections are in **Content** and **Organization**. | Interview |
| P3 | AI errors go **both ways, randomly** (sometimes too high, sometimes too low). This is **inconsistency**, not a fixed harsh/lenient bias, so a simple score offset will not fix it. | Interview |
| P4 | **Weak essays with repeated errors** are scored inconsistently: similar essays get different scores. | Interview |
| P5 | The rubric leaves room for interpretation. When the AI suggested a **range like "3-4"** and let the teacher decide, that helped. | Interview |
| P6 | The rubric's Grammar rule says "≥ 2 basic errors → 3" but never says whether the **same error repeated** counts once or many times. | `MARKING_RULES_CAMBRIDGE_CUOI_KI.md` section 3.1 |
| P7 | When the teacher edits a score, the AI's original score is **overwritten and lost**. The system never learns from corrections and accuracy cannot be measured. | `_review.json` items keep only one `p1`/`p2` score set |
| P8 | Gold-standard examples come from **two hard-coded past classes** (`2607AVCB005`, `2607AVCB006`). New teacher corrections never become examples. | `_load_gold_standard_examples_by_code()` in `src/app_gui.py` |
| P9 | The round 2 arbitrator default `gemini-3.7-flash` is deprecated and silently routed by Google to `gemini-3.8-flash`, so "round 2" is the same model as round 1 and is not independent. | Gemini API deprecations page |

---

## 2. Target design

Grading moves **out of the app and into Antigravity**. The app becomes the tool for collecting essays, exporting jobs, importing results, teacher review, learning from corrections, and uploading to Moodle.

```
App: fetch essays ──► export grading job file
                              │
          Teacher opens Antigravity and starts the "grade class" workflow
                              │
Antigravity: Grader agent ──► Checker agent (different model) ──► validate ──► results file
                              │
App: import results ──► teacher review (uncertain cases first) ──► approve
                              │
App: save AI vs teacher scores ──► accuracy report + new examples + rubric suggestions
                              │
App: upload final scores to Moodle (unchanged)
```

### 2.1 Hard rules (must follow)

1. **The app must never start, call, script or automate Antigravity**, and must never read or reuse Antigravity's login/OAuth tokens. The teacher starts every grading run in Antigravity by hand. Communication is **only through files** in the class folder. (Antigravity's terms forbid using its credentials or quota from other software.)
2. **No grade reaches Moodle without teacher approval.** Keep the current human-in-the-loop review.
3. **Student privacy:** the job file sent to Antigravity must not contain student names or MSSV. Use anonymous IDs (`S001`, `S002`, …). The mapping from anonymous ID to MSSV stays in a local file that Antigravity's workflow never reads.
4. **Rubric changes need teacher approval.** Agents may *propose* rubric edits; they must never edit the marking rules file directly.
5. Keep the Vietnamese UI language, the Moodle upload flow, the class-mixing protection, and existing tests passing. Old `_review.json` files (without the new fields) must still load.

### 2.2 Step A: export (app)

Add a button "Xuất file chấm cho Antigravity" that writes `<class>/<class>_grading_job.json`:

```json
{
  "job_version": 1,
  "class_code": "2607AVCB007",
  "rules_file": "MARKING_RULES_CAMBRIDGE_CUOI_KI.md",
  "rules_version_tag": "<version tag of the rules file>",
  "prompts": { "<prompt_code>": { "part": "P1", "text": "<prompt text>" } },
  "examples_file": "grading_examples/examples_by_prompt_code.json",
  "essays": [
    { "id": "S001", "part": "P1", "prompt_code": "<code>", "text": "<essay>" }
  ]
}
```

Local only (never in the job file): `<class>/<class>_id_map.json` mapping `S001` → MSSV.

### 2.3 Step B: grading (Antigravity, started by the teacher)

Create an Antigravity workflow (for example `/grade-class`, stored where the current Antigravity docs say workflows and rules live) plus a rules file that holds the instructions below.

**Grader agent** (default model: Gemini 4 Neon, high thinking; the teacher can change it):
- Grade in **batches of at most 10 essays from the same prompt code**, like the current prompt clusters. Re-read the rubric and that code's examples for every batch to avoid drift.
- For each criterion (`c`, `o`, `g`, `v`) output:
  - `score`: a whole number 0–5;
  - `range`: e.g. `[3, 4]` when two scores are defensible (P5). It is `null` when certain;
  - `rule_ids`: which rubric rules were applied (see section 2.6);
  - `evidence`: short quotes from the essay that justify the score;
  - `reason_vi`: one short sentence in Vietnamese for the teacher.
- **Content and Organization are graded twice** independently (P2, P3). If the two scores differ, output the range of both and mark the essay for checking.

**Checker agent** (must be a **different model family** from the grader, e.g. Claude in Antigravity, to fix P9):
- Re-grades only flagged essays: any `range`, any disagreement from the double grading, any hard-lock rule (Content 0 or 1), and any essay where the grader's evidence does not support its score.
- Outputs agree / changed score / range, with a one-sentence reason.

**Validation:** before writing the result, the workflow runs `python src/validate_ai_grades.py <results file> <job file>` (to be written; see section 3) and fixes any error it reports.

**Output:** `<class>/<class>_ai_grades.json`:

```json
{
  "job_version": 1,
  "class_code": "2607AVCB007",
  "rules_version_tag": "...",
  "models": { "grader": "<model>", "checker": "<model>" },
  "results": [
    {
      "id": "S001",
      "part": "P1",
      "scores": {
        "c": { "score": 3, "range": [3, 4], "rule_ids": ["C-3a"], "evidence": ["..."], "reason_vi": "..." },
        "o": { "score": 4, "range": null, "rule_ids": ["O-2.1b"], "evidence": ["..."], "reason_vi": "..." },
        "g": { "...": "..." },
        "v": { "...": "..." }
      },
      "flagged": true,
      "checker": { "verdict": "changed", "note_vi": "..." }
    }
  ]
}
```

### 2.4 Step C: import and review (app)

- Button "Nhập kết quả từ Antigravity" reads `<class>_ai_grades.json`, checks `class_code` and anonymous IDs against `<class>_id_map.json` (same protection as the current class-mixing checks), and fills the review screen.
- **Store AI and teacher scores separately** (fixes P7). Each review item gets an `ai` block (the imported scores, ranges, reasons; never edited) and the existing `p1`/`p2` blocks become the **teacher's final** scores. They start as copies of the AI scores.
- **Review UI improvements:**
  - Show the range hint next to each score (e.g. "AI: 3–4") and the evidence quotes.
  - Default sort: **uncertain first** (ranges, checker changes, hard-lock rules), then the rest.
  - One-click "accept AI score" per criterion and per essay.
  - Optional short note field when the teacher changes a score ("why"). This feeds the learning loop.

### 2.5 Step D: learning from corrections (app)

When the teacher approves a class:

1. **Save corrections:** append to `corrections/corrections.jsonl` one line per changed criterion: class, anonymous id, prompt code, part, criterion, AI score, AI range, teacher score, teacher note, rule_ids, essay text.
2. **Accuracy report** (new panel or dialog, per class and across classes), per criterion:
   - exact match %, within ±1 %,
   - average signed difference (positive = AI too lenient, negative = AI too harsh),
   - QWK (quadratic weighted kappa) between AI and teacher,
   - % of essays changed (goal: from 30–60% today to under 15%),
   - how often the true score was inside the AI's range.
3. **Example bank:** replace the hard-coded gold-standard classes (P8) with `grading_examples/examples_by_prompt_code.json`. Essays the teacher corrected by ≥ 1 point on Content or Organization are proposed as new examples, with the teacher's score and note. The teacher ticks which to add. Keep a maximum per prompt code (e.g. 8), preferring examples that cover different score bands. The two existing gold-standard classes are migrated into this file once.
4. **Rubric suggestions:** an Antigravity workflow `/suggest-rubric-fixes` (teacher-started) reads `corrections.jsonl`, finds repeated disagreement patterns (e.g. "AI gives O=4 where teacher gives 3 when sentences are listed one per line"), and writes **proposed** rubric edits to `rubric_suggestions.md` (repo root; `docs/` is git-ignored) for the teacher to accept or reject.

### 2.6 Rubric changes

1. **Give every rule an ID** (e.g. `C-4a`, `C-2B`, `O-2.1a`, `G-3.1`) so grades can cite them and corrections can be grouped by rule.
2. **Repeated errors (fixes P4, P6):** the same error type counts **once** for the error count, **but** if one error type appears in many sentences the Grammar score is capped.
   - **TEACHER TO CONFIRM the cap:** proposed: same error type in ≥ 3 sentences → Grammar max **3**; in most sentences → Grammar max **2** (matches the existing "1–2 points" band). Fill in the final numbers before building.
   - Apply the same idea to repeated misspellings in Vocabulary (count once per word).
3. **Anchor examples per band for Content and Organization:** for each score 0–5, 2–3 short real (anonymised) essays showing exactly that score, taken from the example bank. Add the teacher's reason for each.
4. **Range policy:** the AI may give a range of **at most 1 point** (e.g. 3–4), only when two bands genuinely fit, and must name the rule IDs for both ends.

---

## 3. New files to create

| File | Purpose |
|---|---|
| `src/validate_ai_grades.py` | Checks a results file against its job file: all IDs present, scores 0–5, ranges valid (≤ 1 apart, contain the score), required fields, class code and rules version match. Exits non-zero with clear messages. |
| `grading_examples/examples_by_prompt_code.json` | Example bank (replaces hard-coded gold-standard classes). |
| `corrections/corrections.jsonl` | All teacher corrections (AI vs final). |
| Antigravity workflow `/grade-class` + rules file | Grader + checker instructions from section 2.3. |
| Antigravity workflow `/suggest-rubric-fixes` | Section 2.5 step 4. |
| Tests in `src/test_auto_iuh.py` | Export without MSSV; import with ID check; AI vs teacher scores kept separately; old `_review.json` still loads; validator catches bad files; accuracy metrics (QWK, signed diff) on a small known example. |

---

## 4. Delete in-app API grading (teacher's decision, do it now)

The teacher decided grading runs **only through Antigravity agents**. Remove from the app:
- `_call_gemini_interactions`, `_parse_api_keys`, key/model rotation and `_DAILY_EXHAUSTED_MODELS`, `AVAILABLE_MODELS`, `DEFAULT_MODEL`, `DEFAULT_ARBITRATOR_MODEL`, thinking settings, and the grading functions that call the API (`_grade_tasks_by_prompt_clusters` and the per-cluster/arbitrator call sites);
- the Gemini API key field, model pickers and API grading buttons in the GUI, and the floating progress bar parts that only report API calls;
- `google-genai` from `src/requirements.txt` if nothing else uses it;
- tests that only test API grading; update tests that touch shared code.

Keep: essay fetching (F12/browser), rule profiles and `load_marking_rules()`, prompt clustering logic if the export uses it, the review screen, Excel export and Moodle upload, class-mixing protection. Existing config files may still contain an `api_key` field: ignore it, do not crash.

Do this **after** step 1 of section 0 (backup + commit hash), so the old version can be restored from git history.

---

## 5. Order of work after the Oxford midterm

Section 0 comes first. After the test:

1. Accuracy report (section 2.5 step 2), starting with the Oxford class data.
2. Update `MARKING_RULES_OXFORD_GIUA_KI.md` from the teacher's corrections on the Oxford class (teacher approves every change).
3. Rubric IDs for all rule files + the repeated-error rule in the Cambridge rules.
4. Rest of the review UI improvements (accept buttons, notes).
5. Example bank automation + migration of the Cambridge gold-standard classes.
6. `/suggest-rubric-fixes` workflow.

---

## 6. Open decisions for the teacher

- [ ] **Before the Oxford test:** confirm every ⚠️ GV XÁC NHẬN item in `MARKING_RULES_OXFORD_GIUA_KI.md` (Part 1 main points, Part 2 bands, repeated-error caps, new grammar error list).
- [ ] **Before the Oxford test:** hand-grade ~10 essays per part as the first examples.
- [ ] Grader and checker models in Antigravity (proposed: Gemini 4 Neon + a Claude model).
- [ ] Check Antigravity's data/training settings on the teacher's account before sending real student essays.
- [x] In-app API grading: **delete** (decided; section 4).
