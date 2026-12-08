# Rebuild Spec: Grading with Antigravity Agents

This spec is for Antigravity to improve **IUH Writing AI Suite**. It is based on an interview with the teacher who uses the app (December 2026). Read the whole file before changing code.

Current code: `src/app_gui.py` (GUI + grading), `src/auto_iuh.py`, tests in `src/test_auto_iuh.py`, marking rules in `MARKING_RULES_CAMBRIDGE_CUOI_KI.md`, project history in `PROJECT_MEMORY.md`.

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

## 4. Existing in-app API grading

The interview chose **Antigravity agents only** for grading. Keep the current Gemini API code working but move it behind an "Advanced" option, so the app still works if Antigravity is unavailable. Do not delete it. If kept, fix its round 2 default: `gemini-3.7-flash` must not be the arbitrator (see P9).

---

## 5. Order of work

1. Store AI and teacher scores separately + migration of old files (P7). Small and unblocks everything else.
2. Accuracy report (measure the current state before changing grading).
3. Rubric IDs + repeated-error rule (after the teacher confirms the cap numbers).
4. Export / import + validator + `/grade-class` workflow.
5. Review UI improvements (ranges, uncertain-first sort, notes).
6. Example bank + migration of gold-standard classes.
7. `/suggest-rubric-fixes` workflow.

After step 4, grade one already-approved class again and compare with the teacher's final scores in the accuracy report before using it on a new class.

---

## 6. Open decisions for the teacher

- [ ] Grammar cap numbers for repeated errors (section 2.6).
- [ ] Grader and checker models in Antigravity (proposed: Gemini 4 Neon + a Claude model).
- [ ] Check Antigravity's data/training settings on the teacher's account before sending real student essays.
- [ ] Keep or remove the in-app API grading after the new flow is proven.
