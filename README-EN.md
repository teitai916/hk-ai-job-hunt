# hk-ai-job-hunt

_English version. 中文版見 [README.md](README.md)._

A Hong Kong job-hunt pipeline for WorkBuddy (Skill format). It turns "read job-alert emails → de-duplicate and classify → Excel tracker → tailor an English CV per JD → record applications → check for delisted postings" into one repeatable workflow.

- Skill format: `SKILL.md` (the open WorkBuddy / Claude Skills format)
- Output: the skill creates `output/hk-job-hunt/` inside your current project; every job JSON, the Excel tracker, CVs and PDFs land there
- Language: Hong Kong job-hunt context; CVs are always in English

> ⚠️ **This is the public version of the author's personal workflow.** `SKILL.md` still carries the author's own screening preferences (property & construction first, recruiters excluded, companies you already applied to skipped entirely, etc.). Those rules **do not apply to you** — rewrite them item by item following section 4 before use, otherwise you will get a job list sorted by someone else's preferences.

---

## 1. What it does

| Step | Purpose |
|---|---|
| 1. Import | Parse job-alert emails (`.eml` / `.mbox` / a folder) and saved JobsDB pages (`.html`) into `jobs.json` |
| 2. Aggregate | Keep only postings from the last 30 days; classify industry and priority per job |
| 3. De-duplicate | De-duplicate on company + title; supports company-level exclusion (companies already applied to or excluded are not re-imported) |
| 4. Tracker | Create / merge `output/hk-job-hunt/job-tracker.xlsx` with three independent dimensions: priority, CV status, application status |
| 5. Tailor CV | Rewrite the base CV against the JD; outputs `Company-Title.md` + `_CV.docx` (filenames computed by `scripts/cv_naming.py`) |
| 6. Record applications | Application-confirmation emails (receipts) are recorded automatically as "Applied" |
| 7. Delisting check | Visit each tracker link; mark postings that are gone as "Delisted" |
| 8. Wrap-up | Print a weekly summary (new / de-duplicated / priority split / CV status / current shortlist) |

**What it never does**: it does not read your Gmail directly (you export the emails and hand them over), does not submit applications for you, and does not change status values in your Excel file.

---

## 2. Repository layout

```
hk-ai-job-hunt/
├── SKILL.md                        # Skill body: triggers, 8-step workflow, rules (incl. the author's preferences)
├── README.md                       # Chinese README
├── README-EN.md                    # This file
├── LICENSE                         # MIT
├── .gitignore                      # Keeps out your personal CV base, output/, __pycache__
├── .gitattributes                  # LF normalisation (for macOS / Linux users)
├── skill.png                       # Skill icon
├── scripts/
│   ├── parse_emails.py             # Emails / HTML → jobs.json (stdlib only)
│   ├── build_tracker.py            # jobs.json → Excel tracker (dedupe, classify, sort, annotate)
│   ├── cv_naming.py                # CV filename computation and compliance check (stdlib only)
│   └── build_cv.py                 # md → docx
├── references/
│   ├── base-cv-template.example.md # Placeholder base CV (copy to base-cv-template.md, then fill in)
│   └── base-cv-template.md         # Your real base CV (not shipped here; git-ignored)
└── examples/
    └── sample-jobs.json            # Example jobs.json structure
```

---

## 3. Installation

### Prerequisites

- Python **3.10+**
- Dependencies: `pip install openpyxl python-docx` (`pypdf` optional, only affects PDF filename verification)

### Option A: Upload a ZIP (GUI, simplest)

```powershell
# Run inside the skill folder; git archive packs the committed files only,
# so __pycache__ and untracked files are excluded automatically
git archive --format=zip --prefix=hk-ai-job-hunt/ HEAD -o ..\hk-ai-job-hunt.zip
```

WorkBuddy → **Skills → Add skill → Upload skill** → select the ZIP → enable it → start a new task.
If the upload reports that `SKILL.md` cannot be found, use the flat variant instead (`SKILL.md` sits at the ZIP root):

```powershell
git archive --format=zip HEAD -o ..\hk-ai-job-hunt-flat.zip
```

### Option B: Copy the folder

```bash
git clone https://github.com/<your-account>/hk-ai-job-hunt.git
# User level (available in every project)
cp -r hk-ai-job-hunt ~/.workbuddy/skills/hk-ai-job-hunt
# Or project level (this project only)
cp -r hk-ai-job-hunt <project>/.workbuddy/skills/hk-ai-job-hunt
```

Windows equivalents: `%USERPROFILE%\.workbuddy\skills\` or `<project>\.workbuddy\skills\`.

### Triggering

```
@skill:hk-ai-job-hunt compile this week's Hong Kong job alerts
/hk-ai-job-hunt update the job tracker
```

---

## 4. What you must customise (important)

`SKILL.md` and two of the scripts contain **the author's personal settings**. Change every item below to match your own situation. Editing the docs without editing the scripts produces the worst outcome: rules that are written down but ignored by the code.

### 4.1 Base CV template (mandatory — step 5 cannot run without it)

Step 5 of `SKILL.md` reads `references/base-cv-template.md`. This repo **does not ship that file** (to avoid leaking personal data).

```bash
cp references/base-cv-template.example.md references/base-cv-template.md
```

Then replace the placeholders with your real details: name, contact line, CAREER SUMMARY, CORE COMPETENCIES, WORK EXPERIENCE (each role and its bullets), EDUCATION, LANGUAGES.
`references/base-cv-template.md` is listed in `.gitignore` and **will never be committed** — please keep it that way.

### 4.2 Job target and priority rules (`SKILL.md`)

| Location | The author's setting | What you probably want |
|---|---|---|
| `SKILL.md` frontmatter `description` (line 3) | "in-house digitalisation / IT roles in property & construction are priority" | Your own target industry |
| `SKILL.md` prerequisites (around line 19) | Tracker's three dimensions, including property-first priority | Same as above |
| `SKILL.md` step 2, "target profile and priority filter" (around lines 64–68) | Priority = in-house IT at property / real estate / property management / infrastructure / engineering firms; Normal = other industries plus IT consultancies, outsourcers, system integrators | Your industries, and your preference between in-house (client side) and consultancy (vendor side) |
| `SKILL.md` step 3, "de-duplicate and classify" (around lines 95–96) | Industry buckets and priority derivation rules | Your own buckets (e.g. finance / healthcare / retail) |

### 4.3 Exclusion rules (personal preference)

| Location | The author's setting | Note |
|---|---|---|
| `SKILL.md` step 1, "company-level de-duplication" | Once you have applied to a company, none of its other roles are imported | Delete this if you are happy to hold several roles at one employer |
| `SKILL.md` step 1, "contracts under 1 year" | Contracts shorter than 1 year are marked "Not considered" | Adjust to your tolerance |
| `SKILL.md` tracker "Flag" column notes (around line 110) | `EXCLUDE_MARKERS`: not considered / ignore / do not apply / delisted… | Add or remove keywords |
| `SKILL.md` step 1, "auto-flag recruiters" (around line 111) | Recruiters and staffing agencies are always flagged "Hold" | Delete this if you welcome agency leads |

### 4.4 Hard-coded lists inside the scripts (keep in sync with the docs)

| File | Constant | Effect |
|---|---|---|
| `scripts/build_tracker.py` (around line 81) | `EXCLUDE_MARKERS` | A match in the "Flag" column excludes the job from every actionable list |
| `scripts/build_tracker.py` (around line 98) | `KNOWN_RECRUITER_COMPANIES` | Recruiter / staffing agency names, auto-flagged "Hold" |
| `scripts/build_tracker.py` (from around line 155) | `INDUSTRY_RULES` | Company name or keyword → industry bucket (includes a list of Hong Kong developers such as `新鴻基`; rewrite for your target industries) |
| `scripts/parse_emails.py` (around line 86) | `KNOWN_COMPANY_KEYWORDS` | Well-known companies imported even without a match-rating label |

### 4.5 Optional adjustments

- **CV anonymisation**: step 5 of `SKILL.md` requires that CVs name no specific client and no monetary figures (the author's practice). If you want to name clients, delete that paragraph.
- **CV workflow**: `SKILL.md` 5.0 says "do not tailor a CV per job — pick one of the six finished CVs first". That only makes sense once you have six finished CVs; on first use, ignore it and follow 5.1.
- **Memory / evidence-base paths**: the text mentions `output/career-evidence/evidence-base.md`, `.workbuddy/memory/`, and similar paths that belong to the author's machine. When those files are absent, the related steps degrade into no-ops and do not block the main flow.
- **CV status flow**: `To generate → Pending confirmation → Confirmed` reflects the author's division of labour (AI drafts, the human confirms). Rename the states if you prefer — and update the defaults in the tracker script accordingly.

---

## 5. Data and privacy

- The skill **does not read Gmail**: you export the alert emails (Gmail → download message → `.eml`) and hand them to the skill.
- All output lands in `output/hk-job-hunt/`, which `.gitignore` already excludes: it contains your CVs, tracker and job links. **Do not commit it.**
- Want to share improvements? Commit only the generic parts (`SKILL.md`, `scripts/`, `README*.md`) and keep your personal template and output directory local.

---

## 6. Troubleshooting

| Symptom | Cause and fix |
|---|---|
| Upload says `SKILL.md` not found | The ZIP has one extra folder level; use the flat variant (section 3, Option A) |
| The skill is not triggered automatically | Its `description` does not match how you phrased the request; call it explicitly with `/hk-ai-job-hunt` or `@skill:hk-ai-job-hunt` |
| `ModuleNotFoundError: openpyxl` | `pip install openpyxl python-docx` |
| Every imported job is flagged "Hold" | It matched `KNOWN_RECRUITER_COMPANIES` or `EXCLUDE_MARKERS`; adjust per 4.3 / 4.4 |
| Excel write fails | The tracker is locked by Excel (a `~$job-tracker.xlsx` file exists); close Excel and rerun |
| Mojibake / garbled Chinese on Windows | Run the terminal in UTF-8 (`chcp 65001`) or use PowerShell 7 |

---

## 7. Licence and disclaimer

Released under the **MIT License**, © 2026 teitai916. Full text in [`LICENSE`](LICENSE). Use, modify and redistribute freely; just keep the copyright notice.
The scripts follow a "read what you run" principle — readable, with no minified or obfuscated third-party code — but **no guarantee** is given that parsing any job board yields correct results: platform redesigns will break the parsers, so verify what was imported.

When you apply to a job through this skill, you are responsible for confirming that the posting is genuine and for how much personal data you disclose.
