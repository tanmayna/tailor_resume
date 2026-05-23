# Codex Resume Tailoring Pipeline

This project tailors a base Word resume to a plain-text job description and produces:

- a tailored `.docx`
- an optional PDF export
- archived copies named from the target company, role, and run date

The pipeline works directly against the unpacked Word XML so it can aggressively rewrite resume text while preserving the original layout and one-page constraint.

It uses the Codex CLI with ChatGPT sign-in rather than API keys.

## What It Does

High-level flow:

1. Read `jd.txt`
2. Refresh `resume_unpacked/` from `resume.docx` when needed
3. Parse editable resume sections
4. Classify JD tools with `tool_taxonomy.py`
5. Ask Codex for structured rewrites
6. Optionally run a second pass to expand underfilled text
7. Apply changes back into the DOCX XML
8. Rebuild the `.docx` and optionally export a PDF
9. Archive final artifacts into `resumes_created/`

Key design choices:

- The model returns indexed rewrites instead of echoing the full resume back.
- The flow is intentionally two-step: the first pass handles placement and coverage, and the second pass only expands text that leaves too much unused space.
- Tool classification is explicit in code rather than being left entirely to model judgment.

## Requirements

- Python 3.9+
- Codex CLI installed and signed in with ChatGPT
- LibreOffice if you want PDF export

Install local Python dependencies with:

```bash
python3 -m pip install -r requirements.txt
```

## Quick Start

```bash
bash setup.sh
codex
python3 unpack_resume.py
python3 tailor_resume.py
```

When `codex` opens, choose **Sign in with ChatGPT**.

Before your first real run, customize:

- `resume_parser_config.json`
- `tailoring_rules.md`

## Daily Workflow

### When you update `resume.docx`

```bash
python3 unpack_resume.py
```

This refreshes `resume_unpacked/`, which is the XML snapshot the pipeline edits.

Notes:

- `tailor_resume.py` automatically refreshes `resume_unpacked/` when `resume.docx` is newer.
- Manual unpacking is still useful when you want to inspect the base XML before tailoring.

### For each application

1. Replace the contents of `jd.txt`.
2. Run:

```bash
python3 tailor_resume.py
```

3. Collect the generated artifacts from:

- `output/`
- `resumes_created/`

For faster iteration while tuning:

```bash
SKIP_PDF=1 python3 tailor_resume.py
```

## Customizing For A New Resume

This repo is now designed around two user-editable files:

- `resume_parser_config.json`: tells the parser how to recognize your resume sections
- `tailoring_rules.md`: tells the model how you want the resume rewritten

Recommended onboarding flow for a new user:

1. Put your base resume at `resume.docx`.
2. Map your section headers in `resume_parser_config.json`.
3. Edit the `## Active Rules` section in `tailoring_rules.md`.
4. Run:

```bash
python3 tailor_resume.py --parser-doctor
python3 unpack_resume.py
SKIP_PDF=1 python3 tailor_resume.py
```

5. Inspect these generated debug files:

- `output/effective_parser_config.json`
- `output/parsed_sections.json`
- `output/editable_sections.json`
- `output/parser_doctor.txt`

If the parser did not recognize your resume correctly, update `resume_parser_config.json` and run again.

### Editing `resume_parser_config.json`

The most important keys are:

- `section_aliases`: maps the exact text of your resume headers to the script's canonical buckets like `introduction`, `skills`, `experience`, and `projects`
- `skill_parsing.label_delimiters`: delimiters used for skill rows such as `Data: Python, SQL`
- `skill_parsing.allow_unlabeled_lines`: when `true`, non-labeled lines in the skills section are still treated as editable skill rows
- `experience_parsing.header_separators`: separators that identify non-editable experience header rows such as `Title | Company | Dates`
- `experience_parsing.header_regexes`: optional regex patterns for resumes that use experience headers like `Senior Data Engineer - Acme - 2022-Present`
- `experience_parsing.company_part_index`: which split field should be treated as the employer name

Example:

```json
{
  "section_aliases": {
    "SUMMARY": "introduction",
    "TECHNICAL SKILLS": "skills",
    "WORK EXPERIENCE": "experience",
    "PERSONAL PROJECTS": "projects"
  }
}
```

Regex example:

```json
{
  "experience_parsing": {
    "header_regexes": [
      "^(?P<title>.+?)\\s+-\\s+(?P<company>.+?)(?:\\s+-\\s+.+)?$"
    ]
  }
}
```

### Editing `tailoring_rules.md`

Edit the `## Active Rules` section in plain English.

Good things to put there:

- what should stay immutable
- how aggressive the rewrite should be
- whether the model should emphasize outcomes, tools, leadership, domain knowledge, or keywords
- employer-specific placement rules, if your resume needs them
- truthfulness boundaries for the rewrite

### Parser Doctor

Run this before a full tailoring pass when adapting the repo to a new resume:

```bash
python3 tailor_resume.py --parser-doctor
```

It parses the resume, saves debug artifacts in `output/`, prints section counts, and exits before any Codex call.

## Runtime Configuration

Default profile: `quality`

Profiles:

- `quality`: `gpt-5.4-mini`, `medium` reasoning, repair pass across all editable sections
- `balanced`: `gpt-5.4-mini`, `medium` reasoning, no repair pass
- `fast`: `gpt-5.4-mini`, `low` reasoning, repair pass only for experience bullets

Examples:

```bash
export TAILOR_PROFILE=quality
export TAILOR_PROFILE=balanced
export TAILOR_PROFILE=fast
```

Other useful environment variables:

```bash
export CODEX_MODEL=gpt-5.4-mini
export CODEX_REASONING_EFFORT=medium
export CODEX_TIMEOUT_SECONDS=600
export OUTPUT_BASENAME="Resume - Your Name"
export SKIP_PDF=1
```

Repair-pass override behavior:

- `TAILOR_REPAIR_PASS=1` forces repair on for all editable sections
- `TAILOR_REPAIR_PASS=0` disables repair entirely
- when unset, repair behavior comes from the active profile

## Repository Layout

| Path | Purpose |
|------|---------|
| `tailor_resume.py` | Main tailoring pipeline |
| `unpack_resume.py` | Unpacks `resume.docx` into `resume_unpacked/` |
| `tool_taxonomy.py` | Classifies JD tools as vendor/platform-specific vs open/general |
| `resume_parser_config.json` | User-editable parser configuration for section/header detection |
| `tailoring_rules.md` | User-editable rewrite and placement rules consumed at runtime |
| `setup.sh` | Installs local dependencies and checks required tools |
| `requirements.txt` | Python dependency list |
| `resume.docx` | Local base resume file consumed by the pipeline |
| `jd.txt` | Local plain-text job description for the current application |
| `resume_unpacked/` | Local unpacked resume XML snapshot |
| `output/` | Generated artifacts and debug files |
| `resumes_created/` | Archived final resumes for each run |

Useful generated debug files:

- `output/prompt.txt`
- `output/repair_prompt.txt` when a second pass runs
- `output/replacements.json`
- `output/effective_parser_config.json`
- `output/parsed_sections.json`
- `output/editable_sections.json`
- `output/parser_doctor.txt`
- `output/work/` temporary unpacked working copy used for repacking

Archive naming:

- format: `company - role - YYYY-MM-DD`
- example: `ExampleCo - Senior Data Engineer - 2026-05-19.pdf`
- if the same name already exists, the script appends ` (2)`, ` (3)`, and so on instead of overwriting

## Resume Parsing Behavior

Default aliases include headers such as:

- `INTRODUCTION`
- `EDUCATION`
- `SKILLS`
- `CORE SKILLS`
- `PROFESSIONAL EXPERIENCE`
- `EXPERIENCE`
- `PROJECTS`
- `CERTIFICATIONS`

Editable content is limited to:

- introduction paragraphs
- labeled skill values such as `Data: ...`
- project paragraphs when a `PROJECTS` section exists
- non-header experience bullets and paragraphs

The script does not intentionally rewrite:

- company names
- job titles
- school names
- degree names
- dates
- section headers

## Tool Taxonomy

`tool_taxonomy.py` contains an explicit tool set tuned for data and software roles such as:

- data engineer
- software engineer
- data platform engineer
- data architect

It separates JD tools into:

- `vendor / platform-specific`
- `open-source / general`

Examples:

- vendor/platform: `Databricks`, `Snowflake`, `Looker`, `Power BI`, `AWS`, `Azure`
- open/general: `Python`, `Java`, `SQL`, `Spark`, `PySpark`, `Kubernetes`, `Docker`, `Git`, `Airflow`

Default classification rule:

- if a JD tool is not explicitly classified as vendor/platform-specific, it is treated as open/general

At runtime, `tailor_resume.py` prints the detected JD buckets so you can sanity-check what the taxonomy found.

## GitHub Upload Notes

This repo is designed to keep personal inputs and generated documents local.

The `.gitignore` excludes:

- `resume.docx`
- `jd.txt`
- `resume_unpacked/`
- `output/`
- `resumes_created/`
- other local-only artifacts such as `.DS_Store` and `__pycache__/`

That means you can publish the code and docs without accidentally pushing your resume, job descriptions, or generated application files.

## Limitations

- The pipeline assumes a fixed local file layout and currently expects `resume.docx` and `jd.txt` in the project root.
- The parser is more generic now, but unusual resume layouts may still require tuning `resume_parser_config.json`.
- PDF generation depends on LibreOffice being installed.
- The quality of outputs still depends on the quality of the base resume and the JD text you provide.
