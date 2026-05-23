# Tailoring Rules

This file controls how the model rewrites your resume.

## How To Edit This File

- Edit the `## Active Rules` section in plain English.
- Keep the rules specific to your resume and job-search strategy.
- Add employer-specific rules if certain companies on your resume should avoid or emphasize certain tools.
- Keep the rules truthful and interview-defensible.
- You do not need to write prompt-engineering syntax here. Simple bullets are best.

Examples of useful rules:

- "Keep company names, dates, and degree names unchanged."
- "Make the summary sound more staff-level and platform-focused."
- "Prefer impact and architecture language over implementation detail."
- "Do not mention vendor tools in Acme Corp bullets; use that employer for scale and systems language only."
- "Important JD tools should appear in experience bullets, not only in skills."

## Active Rules

### Objectives

- Make the resume align with as many required and preferred JD qualifications as possible.
- Optimize for JD coverage within the original character budget, not similarity to the old wording.
- Keep all edits truthful and interview-defensible.

### What To Change

- `Introduction`: align the summary with the target role, domain, and priorities.
- `Skills`: prioritize JD-relevant skills, tools, and methods.
- `Experience bullets`: rewrite into PAR-style bullets when possible.
- `Projects`: only if the current resume includes a `PROJECTS` section.

### What Not To Change

- Work experience job titles and core duties.
- Dates on work experience or education.
- Resume formatting, font sizing, spacing, colors, capitalization, or layout.
- The one-page constraint.

### Additional Constraints

- Each replacement must fit within the original character count and should usually use most of the available space.
- Section headers must not be modified.
- Company names, job titles, degree names, school names, and dates are immutable.
- Only the text content of introduction paragraphs, skill lists, experience bullets, and project descriptions should change.
- Do not invent employers, job titles, degrees, certifications, dates, or outcomes that the candidate could not defend in an interview.
- Skills can reinforce tool coverage, but important JD tools should appear in experience bullets when they naturally fit.
- Weave in JD-relevant tools and terminology when they genuinely match the candidate's experience.
