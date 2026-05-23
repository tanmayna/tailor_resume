#!/usr/bin/env python3
from __future__ import annotations

"""
tailor_resume.py — Step 2 of the resume tailoring pipeline.

Reads jd.txt + resume_unpacked/, uses Codex CLI (ChatGPT sign-in) to generate
targeted text replacements, applies them to the resume XML, then outputs a
1-page PDF in output/ using a configurable basename.

Prerequisites:
    python3 unpack_resume.py         # run once per resume.docx update
    jd.txt in the same directory     # swap this for each new job application

Usage:
    python3 tailor_resume.py
    python3 tailor_resume.py --parser-doctor
"""

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from datetime import datetime
from difflib import SequenceMatcher
from pathlib import Path

try:
    from lxml import etree
except ImportError:
    print("ERROR: lxml not installed. Run: pip3 install lxml")
    sys.exit(1)

from tool_taxonomy import extract_tool_buckets

# ── Paths ──────────────────────────────────────────────────────────────────────
SCRIPT_DIR          = Path(__file__).parent.resolve()
JD_PATH             = SCRIPT_DIR / "jd.txt"
RESUME_PATH         = SCRIPT_DIR / "resume.docx"
RESUME_UNPACKED_DIR = SCRIPT_DIR / "resume_unpacked"   # created by unpack_resume.py
OUTPUT_DIR          = SCRIPT_DIR / "output"
RESUMES_CREATED_DIR = SCRIPT_DIR / "resumes_created"
README_PATH         = SCRIPT_DIR / "README.md"
RULES_PATH          = SCRIPT_DIR / "tailoring_rules.md"
PARSER_CONFIG_PATH  = SCRIPT_DIR / "resume_parser_config.json"
OUTPUT_BASENAME     = os.environ.get("OUTPUT_BASENAME", "Resume - Tailored").strip() or "Resume - Tailored"
TAILOR_PROFILE      = os.environ.get("TAILOR_PROFILE", "quality").strip().lower()
PROFILE_DEFAULTS    = {
    "fast": {
        "model": "gpt-5.4-mini",
        "reasoning": "low",
        "repair_sections": ("experience_bullet_tweaks",),
    },
    "balanced": {
        "model": "gpt-5.4-mini",
        "reasoning": "medium",
        "repair_sections": (),
    },
    "quality": {
        "model": "gpt-5.4-mini",
        "reasoning": "medium",
        "repair_sections": (
            "introduction_replacements",
            "skill_replacements",
            "project_replacements",
            "experience_bullet_tweaks",
        ),
    },
}
PROFILE_CONFIG      = PROFILE_DEFAULTS.get(TAILOR_PROFILE, PROFILE_DEFAULTS["quality"])
CODEX_BIN           = os.environ.get("CODEX_BIN", "codex")
CODEX_MODEL         = os.environ.get("CODEX_MODEL", PROFILE_CONFIG["model"])
CODEX_REASONING     = os.environ.get("CODEX_REASONING_EFFORT", PROFILE_CONFIG["reasoning"])
CODEX_TIMEOUT       = int(os.environ.get("CODEX_TIMEOUT_SECONDS", "600"))
DEFAULT_REPAIR_SECTIONS = set(PROFILE_CONFIG["repair_sections"])
REPAIR_PASS_OVERRIDE = os.environ.get("TAILOR_REPAIR_PASS")
if REPAIR_PASS_OVERRIDE is None:
    REPAIR_SECTION_KEYS = set(DEFAULT_REPAIR_SECTIONS)
elif REPAIR_PASS_OVERRIDE.strip().lower() in {"1", "true", "yes", "on"}:
    REPAIR_SECTION_KEYS = {
        "introduction_replacements",
        "skill_replacements",
        "project_replacements",
        "experience_bullet_tweaks",
    }
else:
    REPAIR_SECTION_KEYS = set()
SKIP_PDF            = os.environ.get("SKIP_PDF", "0").strip().lower() in {"1", "true", "yes", "on"}
INTRO_MIN_RATIO     = 0.90
SKILL_MIN_RATIO     = 0.88
EXPERIENCE_MIN_RATIO = 0.95
PROJECT_MIN_RATIO   = 0.90

# Word namespace used throughout the OOXML document
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

# Locate the docx skill's pack.py (used to repack edited XML into a .docx).
# Falls back to a plain ZIP if not found.
SKILL_BASE   = Path.home() / "Library" / "Application Support" / "Claude" / "local-agent-mode-sessions" / "skills-plugin"
PACK_SCRIPT  = None
for p in SKILL_BASE.glob("**/docx/scripts/office/pack.py"):
    PACK_SCRIPT = p
    break

DEFAULT_PARSER_CONFIG = {
    "section_aliases": {
        "INTRODUCTION": "introduction",
        "SUMMARY": "introduction",
        "PROFESSIONAL SUMMARY": "introduction",
        "EDUCATION": "education",
        "SKILLS": "skills",
        "CORE SKILLS": "skills",
        "TECHNICAL SKILLS": "skills",
        "CORE COMPETENCIES": "skills",
        "TECH STACK": "skills",
        "PROFESSIONAL EXPERIENCE": "experience",
        "EXPERIENCE": "experience",
        "WORK EXPERIENCE": "experience",
        "EMPLOYMENT HISTORY": "experience",
        "PROJECTS": "projects",
        "PERSONAL PROJECTS": "projects",
        "CERTIFICATIONS": "certifications",
    },
    "skill_parsing": {
        "label_delimiters": [":"],
        "allow_unlabeled_lines": True,
        "synthetic_label_prefix": "skills_line",
    },
    "experience_parsing": {
        "header_separators": ["|"],
        "header_regexes": [],
        "company_part_index": 1,
        "fallback_company_part_index": 0,
    },
}


# ── Local configuration ───────────────────────────────────────────────────────

def deep_merge_dict(base: dict, override: dict) -> dict:
    """Recursively merge a user override dict into defaults."""
    merged = dict(base)
    for key, value in override.items():
        if isinstance(value, dict) and isinstance(merged.get(key), dict):
            merged[key] = deep_merge_dict(merged[key], value)
        else:
            merged[key] = value
    return merged


def canonicalize_header(text: str) -> str:
    """Normalize resume header text so config aliases can match reliably."""
    return re.sub(r"\s+", " ", text.strip()).upper()


def load_parser_config() -> dict:
    """Load parser behavior from JSON so users can adapt the repo to new resumes."""
    if PARSER_CONFIG_PATH.exists():
        try:
            user_config = json.loads(PARSER_CONFIG_PATH.read_text(encoding="utf-8"))
        except json.JSONDecodeError as exc:
            print(f"ERROR: Could not parse {PARSER_CONFIG_PATH.name}: {exc}")
            sys.exit(1)
    else:
        user_config = {}

    config = deep_merge_dict(DEFAULT_PARSER_CONFIG, user_config)

    alias_map = {}
    for raw_header, section_key in config.get("section_aliases", {}).items():
        normalized_header = canonicalize_header(str(raw_header))
        normalized_section = str(section_key).strip().lower()
        if normalized_header and normalized_section:
            alias_map[normalized_header] = normalized_section
    config["section_aliases"] = alias_map

    skill_parsing = config.setdefault("skill_parsing", {})
    label_delimiters = [
        str(item) for item in skill_parsing.get("label_delimiters", [":"]) if str(item)
    ]
    skill_parsing["label_delimiters"] = label_delimiters or [":"]
    skill_parsing["allow_unlabeled_lines"] = bool(skill_parsing.get("allow_unlabeled_lines", True))
    skill_parsing["synthetic_label_prefix"] = (
        str(skill_parsing.get("synthetic_label_prefix", "skills_line")).strip() or "skills_line"
    )

    experience_parsing = config.setdefault("experience_parsing", {})
    header_separators = [
        str(item) for item in experience_parsing.get("header_separators", ["|"]) if str(item)
    ]
    experience_parsing["header_separators"] = header_separators or ["|"]
    header_regexes = [
        str(item) for item in experience_parsing.get("header_regexes", []) if str(item).strip()
    ]
    experience_parsing["header_regexes"] = header_regexes
    experience_parsing["company_part_index"] = int(experience_parsing.get("company_part_index", 1))
    experience_parsing["fallback_company_part_index"] = int(
        experience_parsing.get("fallback_company_part_index", 0)
    )

    return config


# ── Codex CLI integration ──────────────────────────────────────────────────────

def get_codex_bin() -> str:
    """Locate the Codex CLI binary used for ChatGPT-based OAuth auth."""
    path_bin = shutil.which(CODEX_BIN)
    if path_bin:
        return path_bin
    print(f"ERROR: Codex CLI not found: {CODEX_BIN}")
    print("Install it first, then run `codex` once and choose 'Sign in with ChatGPT'.")
    sys.exit(1)


def build_output_schema() -> dict:
    """JSON Schema for the final structured replacement payload."""
    indexed_replacement = {
        "type": "object",
        "properties": {
            "index": {"type": "integer", "minimum": 1},
            "new": {"type": "string"},
        },
        "required": ["index", "new"],
        "additionalProperties": False,
    }
    labeled_skill = {
        "type": "object",
        "properties": {
            "label": {"type": "string"},
            "new": {"type": "string"},
        },
        "required": ["label", "new"],
        "additionalProperties": False,
    }
    return {
        "type": "object",
        "properties": {
            "introduction_replacements": {
                "type": "array",
                "items": indexed_replacement,
            },
            "skill_replacements": {
                "type": "array",
                "items": labeled_skill,
            },
            "project_replacements": {
                "type": "array",
                "items": indexed_replacement,
            },
            "experience_bullet_tweaks": {
                "type": "array",
                "items": indexed_replacement,
            },
        },
        "required": [
            "introduction_replacements",
            "skill_replacements",
            "project_replacements",
            "experience_bullet_tweaks",
        ],
        "additionalProperties": False,
    }


def parse_args() -> argparse.Namespace:
    """Parse optional CLI switches for validation and parser inspection."""
    parser = argparse.ArgumentParser(description="Tailor a resume to the current jd.txt")
    parser.add_argument(
        "--parser-doctor",
        action="store_true",
        help="parse the resume, save parser debug files, print a preview, and exit before calling Codex",
    )
    return parser.parse_args()


def call_codex(prompt: str, codex_bin: str) -> dict:
    """
    Send the prompt to Codex CLI in non-interactive mode and read back JSON.

    We use `codex exec` with `--output-schema` so the final message is forced
    into a stable JSON shape without relying on API keys.
    """
    print(f"  Calling Codex ({CODEX_MODEL}, reasoning={CODEX_REASONING})...", flush=True)

    with tempfile.NamedTemporaryFile(mode="w", suffix=".json", delete=False, encoding="utf-8") as schema_file:
        json.dump(build_output_schema(), schema_file, indent=2)
        schema_path = schema_file.name

    with tempfile.NamedTemporaryFile(mode="w", suffix=".json", delete=False, encoding="utf-8") as output_file:
        output_path = output_file.name

    command = [
        codex_bin,
        "exec",
        "--model",
        CODEX_MODEL,
        "-c",
        f'model_reasoning_effort="{CODEX_REASONING}"',
        "--sandbox",
        "read-only",
        "--skip-git-repo-check",
        "--ignore-user-config",
        "--color",
        "never",
        "--output-schema",
        schema_path,
        "--output-last-message",
        output_path,
        "-",
    ]

    try:
        result = subprocess.run(
            command,
            input=prompt,
            text=True,
            capture_output=True,
            timeout=CODEX_TIMEOUT,
        )
    except subprocess.TimeoutExpired:
        print(f"\n  ERROR: Codex timed out after {CODEX_TIMEOUT} s")
        sys.exit(1)
    finally:
        if Path(schema_path).exists():
            os.unlink(schema_path)

    if result.returncode != 0:
        print(f"\n  ERROR: Codex exited {result.returncode}.")
        if result.stderr:
            print(f"  stderr: {result.stderr[:800].strip()}")
        elif result.stdout:
            print(f"  stdout: {result.stdout[:800].strip()}")
        print("  If you have not signed in yet, run `codex` once and choose 'Sign in with ChatGPT'.")
        print("  If Codex is installed but broken, reinstall it with `brew install --cask codex` or `npm install -g @openai/codex@latest`.")
        sys.exit(1)

    try:
        raw = Path(output_path).read_text(encoding="utf-8").strip()
        return json.loads(raw)
    except json.JSONDecodeError as e:
        print(f"\n  ERROR: Could not parse Codex output as JSON: {e}")
        preview = Path(output_path).read_text(encoding="utf-8")[:400]
        print(f"  Output preview:\n{preview}")
        sys.exit(1)
    finally:
        if Path(output_path).exists():
            os.unlink(output_path)


# ── Text extraction ────────────────────────────────────────────────────────────

def extract_text_from_xml(doc_xml_path: Path) -> str:
    """
    Pull plain text out of a Word document.xml by concatenating all <w:t> runs
    paragraph by paragraph. Returns one paragraph per line.
    """
    root = etree.parse(str(doc_xml_path)).getroot()
    paragraphs = []
    for p in root.iter(f"{{{W_NS}}}p"):
        texts = [t.text for t in p.iter(f"{{{W_NS}}}t") if t.text]
        if texts:
            paragraphs.append("".join(texts))
    return "\n".join(paragraphs)


def extract_text_from_txt(txt_path: Path) -> str:
    """Read plain text from jd.txt."""
    return txt_path.read_text(encoding="utf-8-sig")


def collapse_spaces(text: str) -> str:
    """Normalize repeated whitespace to single spaces."""
    return re.sub(r"\s+", " ", text).strip()


def sanitize_filename_component(text: str, fallback: str) -> str:
    """Make a JD-derived string safe and readable for filenames."""
    cleaned = collapse_spaces(text)
    cleaned = cleaned.replace("/", " ").replace(":", " ").replace("|", " ")
    cleaned = re.sub(r"[^A-Za-z0-9&().,' -]+", "", cleaned)
    cleaned = collapse_spaces(cleaned).strip(" .-")
    return cleaned or fallback


def extract_company_and_role(jd_text: str) -> tuple[str, str]:
    """
    Best-effort extraction of company and role from the JD text.

    Expected output is used only for archival filenames, so we prefer readable
    fallbacks over failing hard when the JD format varies.
    """
    text = collapse_spaces(jd_text)

    company = ""
    role = ""

    hiring_match = re.search(
        r"([A-Z][A-Za-z0-9&'.()/-]*(?:\s+[A-Z][A-Za-z0-9&'.()/-]*)*)\s+is hiring\s+(?:an?|the)\s+(.+?)(?:\s+with\b|\s+to\b|\s+who\b|\s+based\b|[.,]|$)",
        text,
        re.IGNORECASE,
    )
    if hiring_match:
        company = hiring_match.group(1).strip()
        role_fragment = hiring_match.group(2).strip()
    else:
        role_fragment = ""

    if not company:
        company_patterns = (
            r"\bat\s+([A-Z][A-Za-z0-9&'.()/-]*(?:\s+[A-Z][A-Za-z0-9&'.()/-]*)*)",
            r"\bjoin\s+([A-Z][A-Za-z0-9&'.()/-]*(?:\s+[A-Z][A-Za-z0-9&'.()/-]*)*)",
            r"\bfor\s+([A-Z][A-Za-z0-9&'.()/-]*(?:\s+[A-Z][A-Za-z0-9&'.()/-]*)*)",
        )
        for pattern in company_patterns:
            match = re.search(pattern, text)
            if match:
                company = match.group(1).strip()
                break

    role_patterns = (
        r"((?:Staff|Senior|Sr\.?|Lead|Principal|Junior|Jr\.?|Mid-Level|Mid|Manager|Director|Head|VP|Vice President)?\s*(?:Data Platform Engineer|Data Engineer|Software Engineer|Data Architect|Platform Engineer|Analytics Engineer|Machine Learning Engineer|Data Scientist))",
        r"((?:Staff|Senior|Sr\.?|Lead|Principal|Junior|Jr\.?|Mid-Level|Mid|Manager|Director|Head|VP|Vice President)?\s*[A-Z][A-Za-z/ -]*Engineer)",
        r"((?:Staff|Senior|Sr\.?|Lead|Principal|Junior|Jr\.?|Mid-Level|Mid|Manager|Director|Head|VP|Vice President)?\s*[A-Z][A-Za-z/ -]*Architect)",
    )

    search_spaces = [role_fragment, text]
    for space in search_spaces:
        if not space:
            continue
        for pattern in role_patterns:
            match = re.search(pattern, space, re.IGNORECASE)
            if match:
                role = collapse_spaces(match.group(1))
                break
        if role:
            break

    if not role and role_fragment:
        role = collapse_spaces(role_fragment)
        role = re.sub(
            r"^(driven|talented|experienced|passionate|innovative|creative|motivated|skilled|proven)\s+",
            "",
            role,
            flags=re.IGNORECASE,
        )

    company = sanitize_filename_component(company, "Unknown Company")
    role = sanitize_filename_component(role, "Unknown Role")
    return company, role


def build_resume_archive_basename(jd_text: str) -> str:
    """Build `company - role - created date` basename for archived outputs."""
    company, role = extract_company_and_role(jd_text)
    created_date = datetime.now().strftime("%Y-%m-%d")
    return f"{company} - {role} - {created_date}"


def next_available_path(path: Path) -> Path:
    """Avoid clobbering an archived resume if the same basename already exists."""
    if not path.exists():
        return path
    stem = path.stem
    suffix = path.suffix
    counter = 2
    while True:
        candidate = path.with_name(f"{stem} ({counter}){suffix}")
        if not candidate.exists():
            return candidate
        counter += 1


def ensure_resume_unpacked_current() -> None:
    """
    Refresh resume_unpacked/ automatically when resume.docx is newer.

    This prevents the pipeline from silently reading an old unpacked snapshot
    after the source resume has been updated.
    """
    if not RESUME_PATH.exists():
        print(f"ERROR: Resume not found at {RESUME_PATH}")
        print("Place your resume.docx in the same folder as this script.")
        sys.exit(1)

    unpacked_doc = RESUME_UNPACKED_DIR / "word" / "document.xml"
    needs_refresh = not unpacked_doc.exists()
    if not needs_refresh:
        needs_refresh = RESUME_PATH.stat().st_mtime > unpacked_doc.stat().st_mtime

    if not needs_refresh:
        return

    print("  Refreshing resume_unpacked/ from resume.docx...")
    result = subprocess.run([sys.executable, str(SCRIPT_DIR / "unpack_resume.py")], text=True)
    if result.returncode != 0:
        print("ERROR: Failed to refresh resume_unpacked/.")
        sys.exit(1)


def normalize_section_header(line: str, parser_config: dict) -> str | None:
    """Return the normalized section key for a resume header line."""
    return parser_config["section_aliases"].get(canonicalize_header(line))


def parse_resume_sections(unpacked_dir: Path, parser_config: dict) -> dict:
    """
    Split the resume text into named sections (education, experience, etc.)
    so we can give the model focused context about what it's allowed to change.
    """
    text = extract_text_from_xml(unpacked_dir / "word" / "document.xml")
    lines = text.split("\n")

    sections: dict = {}
    current = "header"
    sections[current] = []

    for line in lines:
        normalized = normalize_section_header(line, parser_config)
        if normalized:
            current = normalized
            sections.setdefault(current, [])
        else:
            sections.setdefault(current, [])
            sections[current].append(line)

    # Drop blank lines to keep the prompt lean
    for k in sections:
        sections[k] = [l for l in sections[k] if l.strip()]

    return sections


# ── Character budgets ──────────────────────────────────────────────────────────

def build_synthetic_skill_label(prefix: str, counter: int) -> str:
    """Create stable synthetic labels for unlabeled skill lines."""
    safe_prefix = re.sub(r"[^A-Za-z0-9_]+", "_", prefix).strip("_") or "skills_line"
    return f"{safe_prefix}_{counter}"


def extract_skill_lines(resume_sections: dict, parser_config: dict) -> list[dict]:
    """Extract editable skill rows, including unlabeled lines when configured."""
    skill_lines = []
    parsing = parser_config["skill_parsing"]
    delimiters = parsing["label_delimiters"]
    allow_unlabeled_lines = parsing["allow_unlabeled_lines"]
    synthetic_label_prefix = parsing["synthetic_label_prefix"]
    synthetic_counter = 1
    for source_index, line in enumerate(resume_sections.get("skills", []), 1):
        line = line.strip()
        if not line:
            continue
        split_pair = None
        used_delimiter = ""
        for delimiter in delimiters:
            if delimiter in line:
                candidate = line.split(delimiter, 1)
                if len(candidate) == 2 and candidate[0].strip() and candidate[1].strip():
                    split_pair = candidate
                    used_delimiter = delimiter
                    break
        if split_pair:
            label, value = split_pair
            skill_lines.append({
                "label": label.strip(),
                "old": value.strip(),
                "kind": "labeled",
                "delimiter": used_delimiter,
                "source_text": line,
                "source_index": source_index,
            })
            continue

        if allow_unlabeled_lines:
            synthetic_label = build_synthetic_skill_label(synthetic_label_prefix, synthetic_counter)
            skill_lines.append({
                "label": synthetic_label,
                "old": line,
                "kind": "unlabeled",
                "delimiter": "",
                "source_text": line,
                "source_index": source_index,
            })
            synthetic_counter += 1

    return skill_lines


def extract_experience_header_company(line: str, parser_config: dict) -> str | None:
    """Return company context when a line looks like an experience header."""
    parsing = parser_config["experience_parsing"]
    separators = parsing["header_separators"]
    company_part_index = parsing["company_part_index"]
    fallback_part_index = parsing["fallback_company_part_index"]

    for separator in separators:
        if separator in line:
            parts = [collapse_spaces(part) for part in line.split(separator)]
            header_parts = [part for part in parts if part]
            if not header_parts:
                continue
            if 0 <= company_part_index < len(header_parts):
                return header_parts[company_part_index]
            if 0 <= fallback_part_index < len(header_parts):
                return header_parts[fallback_part_index]
            return header_parts[0]

    for pattern in parsing.get("header_regexes", []):
        match = re.match(pattern, line)
        if not match:
            continue
        if "company" in match.groupdict():
            company = collapse_spaces(match.group("company"))
            if company:
                return company
        for group in match.groups():
            company = collapse_spaces(group)
            if company:
                return company
        fallback = collapse_spaces(line)
        if fallback:
            return fallback

    return None


def measure_skill_budgets(resume_sections: dict, parser_config: dict) -> dict[str, int]:
    """
    Read the original skill line lengths so we can tell the model exactly how
    many characters each replacement skill line may use.
    """
    return {
        item["label"]: len(item["old"])
        for item in extract_skill_lines(resume_sections, parser_config)
    }


def extract_experience_items(resume_sections: dict, parser_config: dict) -> list[dict]:
    """Track each editable experience line together with its employer context."""
    items = []
    current_company = ""
    for source_index, line in enumerate(resume_sections.get("experience", []), 1):
        header_company = extract_experience_header_company(line, parser_config)
        if header_company:
            current_company = header_company
            continue
        if line.strip():
            items.append({
                "company": current_company,
                "old": line,
                "source_index": source_index,
            })
    return items


def summarize_editable_sections(editable_sections: dict) -> dict[str, int]:
    """Small parser-doctor summary for quick terminal feedback."""
    return {
        "introduction": len(editable_sections.get("introduction", [])),
        "skills": len(editable_sections.get("skills", [])),
        "projects": len(editable_sections.get("projects", [])),
        "experience": len(editable_sections.get("experience", [])),
    }


def build_parser_doctor_report(
    parser_config: dict,
    resume_sections: dict,
    editable_sections: dict,
) -> str:
    """Human-readable parse preview to help users tune config files."""
    summary = summarize_editable_sections(editable_sections)
    skill_items = editable_sections.get("skills", [])
    experience_items = editable_sections.get("experience", [])
    lines = [
        "Parser Doctor Report",
        "",
        f"Detected sections: {', '.join(resume_sections.keys())}",
        f"Editable counts: introduction={summary['introduction']}, skills={summary['skills']}, projects={summary['projects']}, experience={summary['experience']}",
        "",
        "Skill preview:",
    ]
    if skill_items:
        for item in skill_items[:8]:
            lines.append(
                f"- {item['label']} ({item.get('kind', 'unknown')}): {item['old'][:120]}"
            )
    else:
        lines.append("- No editable skill lines detected")

    lines.extend(["", "Experience preview:"])
    if experience_items:
        for item in experience_items[:8]:
            company = item.get("company") or "Unknown company"
            lines.append(f"- ({company}) {item['old'][:120]}")
    else:
        lines.append("- No editable experience lines detected")

    regexes = parser_config["experience_parsing"].get("header_regexes", [])
    lines.extend([
        "",
        f"Experience header regexes: {len(regexes)} configured",
    ])
    if regexes:
        lines.extend(f"- {pattern}" for pattern in regexes)

    return "\n".join(lines) + "\n"


def write_parser_debug_files(parser_config: dict, resume_sections: dict, editable_sections: dict) -> None:
    """Save parser outputs so a new user can tune the config without guessing."""
    (OUTPUT_DIR / "effective_parser_config.json").write_text(
        json.dumps(parser_config, indent=2),
        encoding="utf-8",
    )
    (OUTPUT_DIR / "parsed_sections.json").write_text(
        json.dumps(resume_sections, indent=2),
        encoding="utf-8",
    )
    (OUTPUT_DIR / "editable_sections.json").write_text(
        json.dumps(editable_sections, indent=2),
        encoding="utf-8",
    )
    (OUTPUT_DIR / "parser_doctor.txt").write_text(
        build_parser_doctor_report(parser_config, resume_sections, editable_sections),
        encoding="utf-8",
    )


def get_editable_sections(resume_sections: dict, parser_config: dict) -> dict:
    """
    Build only the parts of the resume the model may change. Experience header
    rows are excluded so we do not spend tokens asking the model to ignore them.
    """
    return {
        "introduction": list(resume_sections.get("introduction", [])),
        "skills": extract_skill_lines(resume_sections, parser_config),
        "projects": list(resume_sections.get("projects", [])),
        "experience": extract_experience_items(resume_sections, parser_config),
    }


# ── Prompt construction ────────────────────────────────────────────────────────

def extract_markdown_section(content: str, heading: str) -> str | None:
    """Return the body of a `## Heading` markdown section, if present."""
    pattern = rf"^## {re.escape(heading)}\n(.*?)(?=^## |\Z)"
    match = re.search(pattern, content, re.DOTALL | re.MULTILINE)
    return match.group(1).strip() if match else None


def read_rules() -> tuple[str, str]:
    """Load tailoring rules from a dedicated markdown file, with README fallback."""
    if RULES_PATH.exists():
        content = RULES_PATH.read_text(encoding="utf-8")
        section = extract_markdown_section(content, "Active Rules")
        if section:
            return section, f"{RULES_PATH.name} (## Active Rules)"
        return content.strip(), RULES_PATH.name

    if README_PATH.exists():
        content = README_PATH.read_text(encoding="utf-8")
        section = extract_markdown_section(content, "Rules")
        if section:
            return section, f"{README_PATH.name} (legacy ## Rules)"
        return content.strip(), README_PATH.name

    fallback = "Tailor the resume to match the job description. Preserve all formatting and dates."
    return fallback, "built-in fallback rules"


def build_prompt(jd_text: str, editable_sections: dict, rules: str,
                 skill_budgets: dict[str, int]) -> str:
    """
    Construct the model prompt. We only pass the changeable sections
    (introduction, skills, projects, experience) to keep the prompt short and fast.
    """
    resume_excerpt = ""
    for section_name in ("introduction", "skills", "projects", "experience"):
        lines = editable_sections.get(section_name, [])
        if not lines:
            continue
        resume_excerpt += f"\n=== {section_name.upper()} ===\n"
        if section_name == "skills":
            for item in lines:
                if item.get("kind") == "labeled":
                    delimiter = item.get("delimiter", ":")
                    resume_excerpt += f"  {item['label']}{delimiter} {item['old']}\n"
                else:
                    resume_excerpt += f"  {item['label']}: {item['old']}\n"
        elif section_name == "experience":
            for idx, item in enumerate(lines, 1):
                company = item.get("company", "").strip() or "Unknown company"
                resume_excerpt += f"  [{idx}] ({company}) {item['old']}\n"
        else:
            for idx, line in enumerate(lines, 1):
                resume_excerpt += f"  [{idx}] {line}\n"

    skill_constraints = "\n".join(
        f"- skill_replacements for '{label}' must be {budget} characters or fewer"
        for label, budget in skill_budgets.items()
    ) or "- No skill replacements unless a labeled SKILLS line exists"
    jd_tool_buckets = extract_tool_buckets(jd_text)
    vendor_tools = ", ".join(jd_tool_buckets["vendor_platform"]) or "None detected"
    open_tools = ", ".join(jd_tool_buckets["open_general"]) or "None detected"

    return f"""You are a resume optimization expert. Tailor a resume to a job description.

TAILORING RULES:
{rules}

PRIMARY GOAL:
- Maximize alignment to the job description so the resume appears to satisfy most or all required and preferred qualifications
- Character count is the fidelity constraint, not similarity to the original wording
- You may rewrite aggressively, add JD-specific terminology, and reorganize sentence structure as long as each replacement fits its original character budget

HARD LENGTH CONSTRAINTS (resume must stay 1 page — do NOT exceed these):
{skill_constraints}
- introduction_replacements should usually use {int(INTRO_MIN_RATIO * 100)}% to 100% of the original character length
- experience_bullet_tweaks should usually use {int(EXPERIENCE_MIN_RATIO * 100)}% to 100% of the original character length
- project_replacements should usually use {int(PROJECT_MIN_RATIO * 100)}% to 100% of the original character length
- skill_replacements should usually use {int(SKILL_MIN_RATIO * 100)}% to 100% of the original character length
- Every other "new" value must be EQUAL OR SHORTER in characters than the "old" value
- If a replacement would be longer, compress wording but keep as many JD-relevant requirements, tools, and outcomes as possible

EXPLICIT JD TOOL CLASSIFICATION:
- Vendor / platform-specific tools detected in this JD: {vendor_tools}
- Open-source / general tools detected in this JD: {open_tools}
- Follow this classification exactly when deciding where a tool may appear in the resume
- If a JD tool is not explicitly identified as vendor / platform-specific by this classification, treat it as open-source / general by default

ADDITIONAL CONSTRAINTS:
- Return ONLY valid JSON — no markdown fences, no explanation text
- Do NOT change job titles, company names, school names, degrees, or dates
- Do NOT change section headers (INTRODUCTION, SKILLS, PROFESSIONAL EXPERIENCE, etc.)
- Only change the numbered introduction paragraphs, skill values after labels, numbered project paragraphs, and numbered non-header experience paragraphs shown below
- Some skill labels may be synthetic placeholders such as `skills_line_1`; for those, the `new` value should be the full replacement line text for that unlabeled skills row
- Do NOT preserve original wording just because it is already there; rewrite for stronger JD coverage
- Avoid short, telegraphic summaries; use the available characters
- Experience items include employer context in parentheses; obey any employer-specific constraints from the tailoring rules when rewriting them
- Experience bullets should follow PAR format when possible:
  1. Process or problem context
  2. Action you took
  3. Result or impact
- If a result is not numeric, use a concrete qualitative result
- Treat JD tools in two buckets:
  1. Vendor / closed-source / platform-specific tools such as Databricks, Snowflake, Looker, Tableau, Power BI, Alteryx, or cloud vendor platform names
  2. Open-source or general engineering tools such as Kubernetes, Docker, Git, Jenkins, Linux, or similar broadly-used technologies
- Introduction should quickly position the candidate for the target role, domain, tools, and strengths from the JD
- Skills should prioritize the highest-signal keywords, tools, and methods from the JD
- Weaving in JD-relevant tools and terminology is encouraged when it remains truthful to the candidate's experience

JOB DESCRIPTION:
{jd_text}

CHANGEABLE RESUME SECTIONS:
{resume_excerpt}

Return exactly this JSON structure:

{{
  "introduction_replacements": [
    {{"index": 1, "new": "new paragraph for introduction item 1 (must be <= same length)"}}
  ],
  "skill_replacements": [
    {{
      "label": "exact skill label, e.g. Data or Programming Languages",
      "new": "replacement text after the label (must be <= same length)"
    }}
  ],
  "project_replacements": [
    {{"index": 1, "new": "new project paragraph for project item 1 (must be <= same length)"}}
  ],
  "experience_bullet_tweaks": [
    {{"index": 1, "new": "PAR-style bullet for experience item 1 with strong JD alignment (must be <= same length)"}}
  ]
}}

If a section is absent, return an empty array for it.
For skill_replacements, return only the label and new value. Do not repeat the old value. If the label is synthetic like `skills_line_1`, return the full replacement line as the `new` value.
For numbered sections, use the numeric indices shown in the resume excerpt. Do not repeat the original text.

Count characters carefully. Use as much of the available space as you can without going over."""


def normalize_model_output(raw: dict, editable_sections: dict) -> dict:
    """
    Convert the compact model response into a normalized structure that carries
    the original text for validation, logging, and XML replacement.
    """
    normalized = {
        "introduction_replacements": [],
        "skill_replacements": [],
        "project_replacements": [],
        "experience_bullet_tweaks": [],
    }

    seen_intro = set()
    seen_projects = set()
    seen_experience = set()
    seen_skills = set()
    skills_by_label = {item["label"]: item for item in editable_sections.get("skills", [])}

    for item in raw.get("introduction_replacements", []):
        idx = item.get("index")
        if idx in seen_intro or not isinstance(idx, int):
            continue
        lines = editable_sections.get("introduction", [])
        if 1 <= idx <= len(lines):
            normalized["introduction_replacements"].append({
                "index": idx,
                "old": lines[idx - 1],
                "new": item.get("new", ""),
            })
            seen_intro.add(idx)

    for item in raw.get("project_replacements", []):
        idx = item.get("index")
        if idx in seen_projects or not isinstance(idx, int):
            continue
        lines = editable_sections.get("projects", [])
        if 1 <= idx <= len(lines):
            normalized["project_replacements"].append({
                "index": idx,
                "old": lines[idx - 1],
                "new": item.get("new", ""),
            })
            seen_projects.add(idx)

    for item in raw.get("experience_bullet_tweaks", []):
        idx = item.get("index")
        if idx in seen_experience or not isinstance(idx, int):
            continue
        lines = editable_sections.get("experience", [])
        if 1 <= idx <= len(lines):
            normalized["experience_bullet_tweaks"].append({
                "index": idx,
                "company": lines[idx - 1].get("company", ""),
                "old": lines[idx - 1]["old"],
                "new": item.get("new", ""),
            })
            seen_experience.add(idx)

    for item in raw.get("skill_replacements", []):
        label = item.get("label")
        if not label or label in seen_skills or label not in skills_by_label:
            continue
        skill_item = skills_by_label[label]
        normalized["skill_replacements"].append({
            "label": label,
            "old": skill_item["old"],
            "new": item.get("new", ""),
            "kind": skill_item.get("kind", "labeled"),
            "delimiter": skill_item.get("delimiter", ":"),
            "source_text": skill_item.get("source_text", ""),
            "source_index": skill_item.get("source_index"),
        })
        seen_skills.add(label)

    return normalized


def get_section_min_ratio(section_key: str) -> float:
    """Return the minimum fill target for a replacement array."""
    return {
        "introduction_replacements": INTRO_MIN_RATIO,
        "skill_replacements": SKILL_MIN_RATIO,
        "project_replacements": PROJECT_MIN_RATIO,
        "experience_bullet_tweaks": EXPERIENCE_MIN_RATIO,
    }[section_key]


def collect_underfilled_replacements(replacements: dict, section_keys: set[str] | None = None) -> dict:
    """
    Gather replacements that are still too short relative to their available
    character budget so we can ask the model for a denser second pass.
    """
    sparse = {
        "introduction_replacements": [],
        "skill_replacements": [],
        "project_replacements": [],
        "experience_bullet_tweaks": [],
    }
    target_sections = section_keys or set(sparse.keys())
    for section_key, items in sparse.items():
        if section_key not in target_sections:
            continue
        min_ratio = get_section_min_ratio(section_key)
        for item in replacements.get(section_key, []):
            old = item.get("old", "")
            new = item.get("new", "")
            if not old or not new.strip():
                continue
            min_chars = int(len(old) * min_ratio)
            if len(new) < min_chars:
                sparse[section_key].append(dict(item))
    return sparse


def count_replacement_items(replacements: dict) -> int:
    """Count total items across all replacement arrays."""
    return sum(len(replacements.get(key, [])) for key in (
        "introduction_replacements",
        "skill_replacements",
        "project_replacements",
        "experience_bullet_tweaks",
    ))


def describe_repair_scope(section_keys: set[str]) -> str:
    """Human-readable summary of which sections get a repair pass."""
    if not section_keys:
        return "off"
    all_sections = {
        "introduction_replacements",
        "skill_replacements",
        "project_replacements",
        "experience_bullet_tweaks",
    }
    if section_keys == all_sections:
        return "all sections"
    labels = {
        "introduction_replacements": "introduction",
        "skill_replacements": "skills",
        "project_replacements": "projects",
        "experience_bullet_tweaks": "experience",
    }
    return ", ".join(labels[key] for key in (
        "introduction_replacements",
        "skill_replacements",
        "project_replacements",
        "experience_bullet_tweaks",
    ) if key in section_keys)


def build_expansion_prompt(jd_text: str, sparse_replacements: dict, rules: str) -> str:
    """
    Ask Codex to expand only the replacements that are too short while keeping
    them inside the original character budget.
    """
    section_titles = {
        "introduction_replacements": "INTRODUCTION ITEMS TO EXPAND",
        "skill_replacements": "SKILL ITEMS TO EXPAND",
        "project_replacements": "PROJECT ITEMS TO EXPAND",
        "experience_bullet_tweaks": "EXPERIENCE ITEMS TO EXPAND",
    }
    blocks = []
    for section_key in (
        "introduction_replacements",
        "skill_replacements",
        "project_replacements",
        "experience_bullet_tweaks",
    ):
        items = sparse_replacements.get(section_key, [])
        if not items:
            continue
        lines = [f"\n=== {section_titles[section_key]} ==="]
        min_ratio = get_section_min_ratio(section_key)
        for idx, item in enumerate(items, 1):
            old = item["old"]
            new = item["new"]
            min_chars = int(len(old) * min_ratio)
            if "index" in item:
                lines.append(f"Item {idx} resume_index: {item['index']}")
            if "company" in item:
                lines.append(f"Item {idx} company: {item['company']}")
            if "label" in item:
                lines.append(f"Item {idx} label: {item['label']}")
            lines.append(f"Item {idx} old_char_limit: {len(old)}")
            lines.append(f"Item {idx} target_min_chars: {min_chars}")
            lines.append(f"Item {idx} current_candidate_chars: {len(new)}")
            lines.append(f"Item {idx} old: {old}")
            lines.append(f"Item {idx} current_candidate: {new}")
        blocks.append("\n".join(lines))
    jd_tool_buckets = extract_tool_buckets(jd_text)
    vendor_tools = ", ".join(jd_tool_buckets["vendor_platform"]) or "None detected"
    open_tools = ", ".join(jd_tool_buckets["open_general"]) or "None detected"

    return f"""You are revising resume text that is already tailored to a job description.

Your only task is to expand the listed candidates so they use more of the
available character budget while staying within the original limit.

GOAL:
- Maximize JD coverage and keyword fit
- Fill the available character budget more completely
- Do not stay close to the original wording unless it helps
- For experience bullets, use PAR format when possible: process/problem, action, result
- This is only a padding pass. Keep the existing placement strategy and company constraints intact while using leftover space better

EXPLICIT JD TOOL CLASSIFICATION:
- Vendor / platform-specific tools detected in this JD: {vendor_tools}
- Open-source / general tools detected in this JD: {open_tools}
- Follow this classification exactly when preserving or expanding tool coverage
- If a JD tool is not explicitly identified as vendor / platform-specific by this classification, treat it as open-source / general by default

TAILORING RULES:
{rules}

RULES:
- Return ONLY valid JSON in the required schema
- Include replacements ONLY for the listed items below
- Every "new" must be longer than the current candidate unless it is already at the character limit
- Every "new" must be less than or equal to the original old character count
- Use concrete tools, responsibilities, and outcomes from the JD wherever they fit
- Do not change company names, job titles, schools, degrees, dates, or section headers
- Treat vendor / closed-source / platform-specific tools such as Databricks, Snowflake, Looker, Tableau, Power BI, Alteryx, and cloud vendor platform names differently from open-source or general engineering tools such as Kubernetes, Docker, Git, Jenkins, and Linux
- If a skill label is synthetic like `skills_line_1`, treat the `new` value as the full replacement line for that unlabeled skills row
- Follow any employer-specific, section-specific, or truthfulness constraints from the tailoring rules above
- Keep all expansions truthful and interview-defensible

JOB DESCRIPTION:
{jd_text}

ITEMS THAT NEED EXPANSION:
{"".join(blocks)}

Return exactly this JSON structure:

{{
  "introduction_replacements": [
    {{"index": 1, "new": "expanded paragraph"}}
  ],
  "skill_replacements": [
    {{
      "label": "exact skill label",
      "new": "expanded skill value"
    }}
  ],
  "project_replacements": [
    {{"index": 1, "new": "expanded project paragraph"}}
  ],
  "experience_bullet_tweaks": [
    {{"index": 1, "new": "expanded PAR-style bullet"}}
  ]
}}

Use empty arrays for every section with no listed items."""


def merge_replacements(base: dict, repaired: dict) -> dict:
    """Merge second-pass replacements into the first-pass payload."""
    merged = {
        "introduction_replacements": [dict(item) for item in base.get("introduction_replacements", [])],
        "skill_replacements": [dict(item) for item in base.get("skill_replacements", [])],
        "project_replacements": [dict(item) for item in base.get("project_replacements", [])],
        "experience_bullet_tweaks": [dict(item) for item in base.get("experience_bullet_tweaks", [])],
    }

    def replace_items(section_key: str, key_fn) -> None:
        repaired_map = {
            key_fn(item): item
            for item in repaired.get(section_key, [])
            if item.get("old") and item.get("new")
        }
        if not repaired_map:
            return
        for item in merged[section_key]:
            updated = repaired_map.get(key_fn(item))
            if updated:
                item["new"] = updated["new"]

    replace_items("introduction_replacements", lambda item: item.get("index"))
    replace_items("project_replacements", lambda item: item.get("index"))
    replace_items("experience_bullet_tweaks", lambda item: item.get("index"))
    replace_items("skill_replacements", lambda item: item.get("label"))
    return merged


def validate_lengths(replacements: dict) -> dict:
    """
    Safety net: if any replacement text is longer than the original despite
    the prompt instructions, trim it to prevent page overflow. Short rewrites
    are allowed, but we warn if they leave too much unused space because the
    goal is to pack in JD coverage while staying within the original budget.
    """
    def trim_to_length(text: str, max_chars: int) -> str:
        if len(text) <= max_chars:
            return text
        candidate = text[:max_chars].rstrip()
        cut_points = [candidate.rfind(sep) for sep in ("; ", ", ", ". ", " ")]
        cut = max(cut_points)
        if cut >= int(max_chars * 0.75):
            candidate = candidate[:cut].rstrip(",;:- ")
        return candidate

    def clamp_pair(item: dict, label: str, min_ratio: float) -> None:
        old, new = item.get("old", ""), item.get("new", "")
        if not old:
            return
        if not new.strip():
            item["new"] = old
            print(f"    REVERTED {label} because replacement was blank")
            return
        if len(new) > len(old):
            item["new"] = trim_to_length(new, len(old))
            print(f"    TRIMMED {label} ({len(old)} char limit)")
            new = item["new"]
        min_chars = int(len(old) * min_ratio)
        if new and len(new) < min_chars:
            print(f"    WARNING — {label} is under target fill ({len(new)}/{len(old)} chars)")

    for item in replacements.get("introduction_replacements", []):
        clamp_pair(item, "introduction paragraph", INTRO_MIN_RATIO)

    for item in replacements.get("skill_replacements", []):
        label = item.get("label", "skill line")
        new = item.get("new", "").strip()
        delimiter = item.get("delimiter", ":") or ":"
        prefix_candidates = [
            f"{label}{delimiter}",
            f"{label} {delimiter}",
            f"{label}:",
            f"{label} :",
        ]
        for prefix in prefix_candidates:
            if new.startswith(prefix):
                new = new[len(prefix):].lstrip(f"{delimiter} ").lstrip(": ").strip()
                break
        else:
            bare_label = f"{label} "
            if new.startswith(bare_label):
                new = new[len(bare_label):].strip()
        item["new"] = new
        clamp_pair(item, f"skill line '{label}'", SKILL_MIN_RATIO)

    for item in replacements.get("project_replacements", []):
        clamp_pair(item, "project paragraph", PROJECT_MIN_RATIO)

    for item in replacements.get("experience_bullet_tweaks", []):
        clamp_pair(item, "experience paragraph", EXPERIENCE_MIN_RATIO)

    return replacements


# ── XML editing ────────────────────────────────────────────────────────────────

def apply_replacements(work_dir: Path, replacements: dict, parser_config: dict) -> None:
    """
    Apply all AI-suggested text replacements to the document XML.

    Strategy: find the "old" text in <w:t> elements and swap in the "new" text.
    We preserve the surrounding XML tags completely — only text content changes.
    Two strategies handle both single-run and multi-run paragraphs.
    """
    doc_path = work_dir / "word" / "document.xml"
    tree = etree.parse(str(doc_path))
    root = tree.getroot()
    replaced_count = 0

    def normalize_match_text(text: str) -> str:
        text = text.replace("\u2013", "-").replace("\u2014", "-").replace("\xa0", " ")
        text = re.sub(r"\s+", " ", text.strip().lower())
        return text

    def collect_section_paragraphs() -> dict[str, list[tuple]]:
        sections: dict[str, list[tuple]] = {}
        current = "header"
        for p in root.iter(f"{{{W_NS}}}p"):
            texts = [t.text for t in p.iter(f"{{{W_NS}}}t") if t.text]
            if not texts:
                continue
            full_text = "".join(texts)
            normalized = normalize_section_header(full_text, parser_config)
            if normalized:
                current = normalized
                sections.setdefault(current, [])
                continue
            sections.setdefault(current, [])
            sections[current].append((p, full_text))
        return sections

    section_paragraphs = collect_section_paragraphs()

    def set_text_space_attr(t_elem) -> None:
        if t_elem.text and (t_elem.text[0] == " " or t_elem.text[-1] == " "):
            t_elem.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")

    def overwrite_paragraph_text(p_elem, new_text: str) -> bool:
        t_elems = [t for t in p_elem.iter(f"{{{W_NS}}}t")]
        if not t_elems:
            return False
        t_elems[0].text = new_text
        set_text_space_attr(t_elems[0])
        for t in t_elems[1:]:
            t.text = ""
        return True

    def overwrite_skill_line(item: dict) -> bool:
        label = item.get("label", "Skill")
        new_text = item.get("new", "")
        kind = item.get("kind", "labeled")
        delimiter = item.get("delimiter", ":")
        source_text = item.get("source_text", "")
        for p_elem, full_text in section_paragraphs.get("skills", []):
            if kind == "labeled":
                exact_prefix = f"{label}{delimiter}"
                if source_text and full_text == source_text:
                    prefix = source_text.split(item.get("old", ""), 1)[0] if item.get("old", "") in source_text else f"{exact_prefix} "
                elif full_text.startswith(exact_prefix):
                    prefix = full_text.split(item.get("old", ""), 1)[0] if item.get("old", "") in full_text else f"{exact_prefix} "
                else:
                    continue

                t_elems = [t for t in p_elem.iter(f"{{{W_NS}}}t")]
                if len(t_elems) >= 2:
                    t_elems[0].text = prefix
                    set_text_space_attr(t_elems[0])
                    t_elems[1].text = new_text
                    set_text_space_attr(t_elems[1])
                    for t in t_elems[2:]:
                        t.text = ""
                    return True

                return overwrite_paragraph_text(p_elem, f"{prefix}{new_text}")

            if source_text and full_text == source_text:
                return overwrite_paragraph_text(p_elem, new_text)
        return False

    def find_best_section_match(section_name: str, old_text: str, min_ratio: float = 0.72):
        normalized_old = normalize_match_text(old_text)
        best = None
        best_ratio = 0.0
        for p_elem, full_text in section_paragraphs.get(section_name, []):
            ratio = SequenceMatcher(None, normalized_old, normalize_match_text(full_text)).ratio()
            if ratio > best_ratio:
                best = (p_elem, full_text)
                best_ratio = ratio
        if best and best_ratio >= min_ratio:
            return best[0], best[1], best_ratio
        return None, None, best_ratio

    def replace_in_wt(old_text: str, new_text: str) -> bool:
        """
        Find old_text in the document and replace with new_text.
        Returns True if a replacement was made.

        Strategy 1 — single <w:t>: look for a <w:t> whose text contains old_text
        and do a direct string replacement.

        Strategy 2 — multi-run paragraph: if the text spans several <w:r> runs
        inside one <w:p>, reconstruct the full paragraph text, locate old_text,
        then distribute new_text across the relevant <w:t> elements.
        """
        nonlocal replaced_count

        # Strategy 1: direct single-element match
        for t in root.iter(f"{{{W_NS}}}t"):
            if t.text and old_text in t.text:
                t.text = t.text.replace(old_text, new_text, 1)
                if new_text and (new_text[0] == " " or new_text[-1] == " "):
                    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                replaced_count += 1
                return True

        # Strategy 2: text spread across multiple runs in one paragraph
        for p in root.iter(f"{{{W_NS}}}p"):
            t_elems: list[tuple] = []   # (element, char_start, char_end)
            full = ""
            for t in p.iter(f"{{{W_NS}}}t"):
                if t.text:
                    t_elems.append((t, len(full), len(full) + len(t.text)))
                    full += t.text

            if old_text not in full:
                continue

            start = full.index(old_text)
            end   = start + len(old_text)
            new_remaining = new_text   # inserted into the first overlapping <w:t>

            for t, t_start, t_end in t_elems:
                if t_end <= start or t_start >= end:
                    continue   # not overlapping
                orig = t.text or ""
                ov_s = max(start, t_start) - t_start
                ov_e = min(end,   t_end)   - t_start
                before = orig[:ov_s]
                after  = orig[ov_e:]
                if new_remaining is not None:
                    t.text = before + new_remaining + after
                    new_remaining = None   # only insert text once
                else:
                    t.text = before + after   # erase the rest of old_text
                if t.text and (t.text[0] == " " or t.text[-1] == " "):
                    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")

            replaced_count += 1
            return True

        return False   # old_text not found anywhere

    # ── Introduction ───────────────────────────────────────────────────────────
    for item in replacements.get("introduction_replacements", []):
        if item.get("old") and item.get("new"):
            if replace_in_wt(item["old"], item["new"]):
                print(f"    Replaced introduction:     {item['old'][:45]}")
            else:
                p_elem, matched_text, score = find_best_section_match("introduction", item["old"], min_ratio=0.55)
                if p_elem is not None and overwrite_paragraph_text(p_elem, item["new"]):
                    replaced_count += 1
                    print(f"    Replaced introduction:     {matched_text[:45]} (fuzzy {score:.2f})")

    # ── Skills ─────────────────────────────────────────────────────────────────
    for item in replacements.get("skill_replacements", []):
        if item.get("old") and item.get("new"):
            label = item.get("label", "Skill")
            if overwrite_skill_line(item):
                replaced_count += 1
                print(f"    Replaced skill line:       {label}")
            else:
                skill_source = item.get("source_text") or item.get("old", "")
                if replace_in_wt(skill_source, item["new"]):
                    print(f"    Replaced skill line:       {label} (full line)")
                else:
                    p_elem, matched_text, score = find_best_section_match("skills", skill_source, min_ratio=0.55)
                    if p_elem is not None and overwrite_paragraph_text(p_elem, item["new"]):
                        replaced_count += 1
                        print(f"    Replaced skill line:       {label} (fuzzy {score:.2f})")
                    else:
                        print(f"    WARNING — skill not found: {label}")

    # ── Projects ───────────────────────────────────────────────────────────────
    for item in replacements.get("project_replacements", []):
        if item.get("old") and item.get("new"):
            if replace_in_wt(item["old"], item["new"]):
                print(f"    Replaced project text:     {item['old'][:45]}")
            else:
                p_elem, matched_text, score = find_best_section_match("projects", item["old"])
                if p_elem is not None and overwrite_paragraph_text(p_elem, item["new"]):
                    replaced_count += 1
                    print(f"    Replaced project text:     {matched_text[:45]} (fuzzy {score:.2f})")

    # ── Experience bullets ─────────────────────────────────────────────────────
    for item in replacements.get("experience_bullet_tweaks", []):
        if item.get("old") and item.get("new"):
            if replace_in_wt(item["old"], item["new"]):
                print(f"    Replaced experience text:  {item['old'][:45]}")
            else:
                p_elem, matched_text, score = find_best_section_match("experience", item["old"])
                if p_elem is not None and overwrite_paragraph_text(p_elem, item["new"]):
                    replaced_count += 1
                    print(f"    Replaced experience text:  {matched_text[:45]} (fuzzy {score:.2f})")
                else:
                    print(f"    WARNING — not found:       {item['old'][:45]}")

    print(f"  Total replacements applied: {replaced_count}")

    # Normalize ALL bullet styles to numId="2" (abstractNumId="4": ● at sz=20)
    # This matches the DogBone Capital / Projects style — consistent small filled circles.
    # numId="3" (no explicit size), "4" (Noto Sans Symbols, larger), "5" (Symbol, small dot)
    # all get unified to "2" for a clean, consistent look.
    for num_id in root.iter(f"{{{W_NS}}}numId"):
        val = num_id.get(f"{{{W_NS}}}val")
        if val in ("3", "4", "5"):
            num_id.set(f"{{{W_NS}}}val", "2")
            print(f"    Fixed bullet style: numId {val} → 2")

    # Write the modified XML back to disk
    tree.write(str(doc_path), xml_declaration=True, encoding="UTF-8", standalone=True)


# ── Packaging ─────────────────────────────────────────────────────────────────

def pack_docx(work_dir: Path, output_path: Path) -> None:
    """
    Repack the edited XML directory into a .docx file.
    Tries the skill's pack.py (validates schema) and falls back to plain ZIP.
    """
    if PACK_SCRIPT:
        result = subprocess.run(
            [sys.executable, str(PACK_SCRIPT), str(work_dir), str(output_path)],
            capture_output=True, text=True,
        )
        if result.returncode == 0:
            if result.stdout.strip():
                print(f"  {result.stdout.strip()}")
            return
        # pack.py failed (often a Python-version issue) — fall through to ZIP
        print(f"  pack.py note: {result.stderr[:120].strip()} — using ZIP fallback")

    # Plain ZIP fallback
    with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for root_dir, _, files in os.walk(work_dir):
            for f in files:
                file_path = Path(root_dir) / f
                zf.write(file_path, file_path.relative_to(work_dir))


def convert_to_pdf(docx_path: Path, output_dir: Path):
    """
    Convert a .docx to PDF using macOS Pages (print-as-PDF).
    Falls back to LibreOffice if Pages isn't available.
    Returns the PDF path or None.
    """
    pdf_path = output_dir / (docx_path.stem + ".pdf")
    abs_docx = str(docx_path.resolve())
    abs_pdf  = str(pdf_path.resolve())

    # Preferred: use macOS Pages for faithful "print as PDF" rendering
    if Path("/Applications/Pages.app").exists():
        print("  Converting to PDF with Pages (print-as-PDF)...")
        script = f'''
            tell application "Pages"
                activate
                open POSIX file "{abs_docx}"
                repeat 20 times
                    if (count of documents) > 0 then exit repeat
                    delay 0.5
                end repeat
                if (count of documents) is 0 then error "Pages did not open the document."
                set theDoc to front document
                delay 1
                export theDoc to POSIX file "{abs_pdf}" as PDF
                close theDoc saving no
            end tell
        '''
        try:
            result = subprocess.run(
                ["osascript", "-e", script],
                capture_output=True, text=True, timeout=60,
            )
            if result.returncode == 0 and pdf_path.exists():
                return pdf_path
            print(f"  Pages export failed: {result.stderr[:200].strip()}")
        except subprocess.TimeoutExpired:
            print("  Pages timed out — falling back...")

    # Fallback: LibreOffice headless
    soffice = (
        shutil.which("soffice")
        or ("/Applications/LibreOffice.app/Contents/MacOS/soffice"
            if Path("/Applications/LibreOffice.app").exists() else None)
    )
    if soffice:
        print("  Falling back to LibreOffice...")
        subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(output_dir), str(abs_docx)],
            check=True, capture_output=True, text=True,
        )
        return pdf_path if pdf_path.exists() else None

    print("  WARNING: No PDF converter found (install Pages or LibreOffice).")
    return None


# ── Main ──────────────────────────────────────────────────────────────────────

def main():
    args = parse_args()
    print("=== Resume Tailoring Pipeline ===\n")

    # Validate that required inputs exist
    if not JD_PATH.exists():
        print(f"ERROR: Job description not found at {JD_PATH}")
        print("Place your jd.txt in the same folder as this script.")
        sys.exit(1)

    ensure_resume_unpacked_current()

    OUTPUT_DIR.mkdir(exist_ok=True)
    RESUMES_CREATED_DIR.mkdir(exist_ok=True)

    # ── Step 1: Extract text ───────────────────────────────────────────────────
    print("\n[1/5] Extracting text from documents...")
    parser_config = load_parser_config()
    jd_text = extract_text_from_txt(JD_PATH)
    jd_tool_buckets = extract_tool_buckets(jd_text)
    resume_sections = parse_resume_sections(RESUME_UNPACKED_DIR, parser_config)
    editable_sections = get_editable_sections(resume_sections, parser_config)
    write_parser_debug_files(parser_config, resume_sections, editable_sections)
    print(f"  JD: {len(jd_text):,} chars")
    print(f"  Resume sections: {list(resume_sections.keys())}")
    print(f"  Parser config: {PARSER_CONFIG_PATH.name} ({len(parser_config['section_aliases'])} section aliases)")
    print("  Saved parser debug: output/effective_parser_config.json, output/parsed_sections.json, output/editable_sections.json, output/parser_doctor.txt")
    print(f"  JD vendor/platform tools: {', '.join(jd_tool_buckets['vendor_platform'][:12]) or 'none detected'}")
    print(f"  JD open/general tools:   {', '.join(jd_tool_buckets['open_general'][:12]) or 'none detected'}")
    if args.parser_doctor:
        summary = summarize_editable_sections(editable_sections)
        report_path = OUTPUT_DIR / "parser_doctor.txt"
        print("\nParser doctor summary:")
        print(f"  Introduction lines: {summary['introduction']}")
        print(f"  Skill lines:        {summary['skills']}")
        print(f"  Project lines:      {summary['projects']}")
        print(f"  Experience lines:   {summary['experience']}")
        print(f"  Report:             {report_path}")
        print("\nParser doctor mode exits before any Codex call.")
        return

    codex_bin = get_codex_bin()
    print(f"Codex CLI:   {codex_bin}")
    print(f"Profile:     {TAILOR_PROFILE}")
    print(f"Model:       {CODEX_MODEL}")
    print(f"Reasoning:   {CODEX_REASONING}")
    print(f"Repair pass: {describe_repair_scope(REPAIR_SECTION_KEYS)}")
    print(f"PDF export:  {'skip' if SKIP_PDF else 'on'}")

    # ── Step 2: Measure constraints ────────────────────────────────────────────
    skill_budgets = measure_skill_budgets(resume_sections, parser_config)
    if skill_budgets:
        summary = " | ".join(f"{label}: {budget} chars" for label, budget in skill_budgets.items())
        print(f"\n[2/5] Skill budgets — {summary}")
    else:
        print("\n[2/5] Skill budgets — no labeled skill lines detected")

    # ── Step 3: Read rules ─────────────────────────────────────────────────────
    rules, rules_source = read_rules()
    print(f"      Rules loaded from {rules_source} ({len(rules):,} chars)")

    # ── Step 4: Call Codex ─────────────────────────────────────────────────────
    print("\n[3/5] Generating tailored content with Codex...")
    prompt = build_prompt(jd_text, editable_sections, rules, skill_budgets)
    # Save the prompt for debugging / inspection
    (OUTPUT_DIR / "prompt.txt").write_text(prompt, encoding="utf-8")
    print(f"  Saved prompt to output/prompt.txt")
    raw_replacements = call_codex(prompt, codex_bin)
    replacements = normalize_model_output(raw_replacements, editable_sections)
    replacements = validate_lengths(replacements)
    if REPAIR_SECTION_KEYS:
        sparse_replacements = collect_underfilled_replacements(replacements, REPAIR_SECTION_KEYS)
        sparse_count = count_replacement_items(sparse_replacements)
        if sparse_count:
            print(f"  Repairing {sparse_count} underfilled replacements...")
            repair_prompt = build_expansion_prompt(jd_text, sparse_replacements, rules)
            (OUTPUT_DIR / "repair_prompt.txt").write_text(repair_prompt, encoding="utf-8")
            repair_raw = call_codex(repair_prompt, codex_bin)
            repaired = normalize_model_output(repair_raw, editable_sections)
            repaired = validate_lengths(repaired)
            replacements = merge_replacements(replacements, repaired)
            replacements = validate_lengths(replacements)
    (OUTPUT_DIR / "replacements.json").write_text(json.dumps(replacements, indent=2), encoding="utf-8")
    print(f"  Saved replacements to output/replacements.json")
    print(f"  Intro changes:     {len(replacements.get('introduction_replacements', []))}")
    print(f"  Skill changes:     {len(replacements.get('skill_replacements', []))}")
    print(f"  Project changes:   {len(replacements.get('project_replacements', []))}")
    print(f"  Experience tweaks: {len(replacements.get('experience_bullet_tweaks', []))}")

    # ── Step 5: Apply edits ────────────────────────────────────────────────────
    print("\n[4/5] Applying changes to resume XML...")
    # Copy resume_unpacked/ to a scratch dir — keeps the base copy pristine
    work_dir = OUTPUT_DIR / "work"
    if work_dir.exists():
        shutil.rmtree(work_dir)
    shutil.copytree(RESUME_UNPACKED_DIR, work_dir)
    apply_replacements(work_dir, replacements, parser_config)

    # ── Step 6: Output ─────────────────────────────────────────────────────────
    print("\n[5/5] Building output files...")
    output_docx = OUTPUT_DIR / f"{OUTPUT_BASENAME}.docx"
    pack_docx(work_dir, output_docx)
    print(f"  DOCX: {output_docx}")
    archive_basename = build_resume_archive_basename(jd_text)
    archived_docx = next_available_path(RESUMES_CREATED_DIR / f"{archive_basename}.docx")
    shutil.copy2(output_docx, archived_docx)
    print(f"  Archived DOCX: {archived_docx}")

    if SKIP_PDF:
        print("  PDF:  skipped")
    else:
        pdf_path = convert_to_pdf(output_docx, OUTPUT_DIR)
        if pdf_path:
            print(f"  PDF:  {pdf_path}")
            archived_pdf = next_available_path(RESUMES_CREATED_DIR / f"{archive_basename}.pdf")
            shutil.copy2(pdf_path, archived_pdf)
            print(f"  Archived PDF:  {archived_pdf}")

    print(f"\n=== Done! Output in: {OUTPUT_DIR} ===")


if __name__ == "__main__":
    main()
