# PPTX Translation Playbook (Codex)

Goal: translate PowerPoint (`.pptx`) files from English into a target language while preserving formatting/design and keeping the PPTX structurally valid (no PowerPoint `Repair` / read errors).

## Current Production Workflow (Single Script)

Use:
- `scripts/pptx_translate_auto.py`

This is the only production script required now.

What it does:
1. Reads the source PPTX
2. Extracts slide text by paragraph (with formatting-preserving run markers) and note text from `a:t` runs / note paragraphs
3. Translates text automatically (no manual mapping required)
4. Safely rebuilds the PPTX by replacing only text-run contents in XML while preserving formatting boundaries
5. Writes the translated PPTX (`*_RU.pptx`, `*_SK.pptx`, etc.)

## Translation Backends

`pptx_translate_auto.py` supports:

1. `openai`
- Uses OpenAI API directly
- Requires `OPENAI_API_KEY`

2. `codex-cli`
- Uses local `codex exec` as a translation backend
- Does not require a separate API key in the script if Codex CLI is installed and authenticated

3. `auto` (default)
- Uses `openai` if `OPENAI_API_KEY` is present
- Otherwise falls back to `codex-cli`

## Typical Commands

### 1) One-shot translation (recommended)

```bash
python3 scripts/pptx_translate_auto.py \
  --src "/path/source.pptx" \
  --target-lang Slovak \
  --backend auto \
  --verbose
```

### 2) Save to a specific output file

```bash
python3 scripts/pptx_translate_auto.py \
  --src "/path/source.pptx" \
  --target-lang Slovak \
  --out "/path/source_SK.pptx" \
  --backend auto \
  --verbose
```

### 3) Use translation cache + QC report (recommended for iterative runs)

```bash
python3 scripts/pptx_translate_auto.py \
  --src "/path/source.pptx" \
  --target-lang Slovak \
  --out "/path/source_SK.pptx" \
  --cache-json "/path/source_sk_cache.json" \
  --qc-report "/path/source_sk_qc.json" \
  --backend auto \
  --verbose
```

### 4) Optional glossary (`--glossary-json`)

Use a glossary JSON to pin brand/product terms (for example `HCL`, `BigFix`, `AIOps`, `GenAI`) while still translating the rest of each sentence.

Important:
- If `glossary.json` (or the file path you plan to pass) does not exist, do **not** pass `--glossary-json` on the command line.
- The flag is optional; omit it and the script will run without glossary guidance.


## External Config Files (Editable Without Touching the Script)

These values were intentionally moved out of the script into plain text files:

1. Language aliases / output suffix mapping
- `scripts/language_aliases.txt`
- Format: one entry per line
- Syntax: `alias=CODE`
- Example:
  - `slovak=SK`
  - `русский=RU`

2. Optional glossary JSON (brand/product term handling)
- Pass via `--glossary-json /path/to/glossary.json`
- Format: JSON object `{source_term: target_term}`
- Used to pin brand names, product names, abbreviations, and technical terms while still translating the rest of each sentence.

Notes:
- If the glossary file path does not exist, do **not** pass `--glossary-json`.
- The flag is optional; the script can run without glossary guidance.

## Why the Safe Rebuild Strategy Matters

Direct XML reserialization with `ElementTree` can break PPTX compatibility by:
- rewriting namespace prefixes (`p:`, `p14:`, etc.),
- changing empty tags (for example `<a:t />` vs `<a:t></a:t>`),
- altering XML formatting in ways that PowerPoint tolerates inconsistently,
- causing `Repair` prompts or unreadable PPTX files.

Current strategy:
- parse XML only to read/count text runs,
- translate slide paragraphs as a single string using formatting markers (`[[R:n]]...[[/R:n]]`) and map translated text back to original run boundaries,
- translate fragmented note paragraphs as a single string when needed (to avoid word-by-word output collapse),
- replace text in the original XML string,
- preserve original XML structure and package layout.

## Hard-Won Lessons (Applied in Current Script)

1. Replace only `a:t` contents
- Never rewrite slide/note XML wholesale.

2. Handle both text tag forms
- `<a:t>...</a:t>`
- `<a:t />`

3. Use XML parsing for run counts / validation
- Regex alone is not reliable for counting text runs.
- Regex is acceptable for safe textual substitution into the original XML text.

4. Notes are high-risk (especially long speaker notes)
- Notes often contain fragmented runs and empty runs.
- Run-by-run translation of notes can produce unusable grammar in languages with rich morphology.
- Current script translates heavily fragmented note paragraphs as one paragraph, then writes the result back while preserving XML run count.
- Always spot-check note-heavy slides.

5. Use glossary for brand-heavy sentences
- Do not skip translation of a whole sentence just because it starts with a brand (for example `HCL ...`).
- Keep brand/product names and abbreviations stable with `--glossary-json` entries.
- Let the model translate the descriptive part of mixed strings.
- Use cache overrides for one-off sentence-level fixes that need exact wording.

6. Mixed-format slide text should be translated paragraph-level
- If a slide paragraph has multiple differently formatted runs (bold/regular/etc.), translate the whole paragraph to preserve context.
- Preserve run boundaries with formatting markers and restore translated text back into the original run structure.
- Markers must remain exact (`[[R:n]]...[[/R:n]]`). If markers break, fall back and manually review.

7. Post-build validation is mandatory
- Check that the output PPTX is a valid ZIP container.
- Check that text-run counts match source for all slide/note XML files.

## QC / Validation Checklist (Before Delivery)

1. Output PPTX opens as a ZIP container (`zipfile` test passes).
2. `Replace mismatches = 0`
3. `Post-check mismatches = 0`
4. Spot-check:
- long text slides,
- note-heavy slides,
- product description slides (strings beginning with vendor/product names).
5. Review `qc-report` (if generated):
- unresolved untranslated strings,
- suspicious long English leftovers.
6. Marker hygiene checks (for paragraph-level slide translation):
- Search the output PPTX XML for leaked formatting tokens (for example `[[R:`); expected result is none.
- If the script logs/records paragraph fallback cases, review those slides manually.

## Operator Communication During Runs (Codex)

When running `scripts/pptx_translate_auto.py` with `--verbose` in an assisted session:
- Report the start of each translation batch to the user (based on script output, for example `Translating batch 1 (1-60 / 182)...`).
- Report the completion of each batch when the script prints progress for the next batch or when the run finishes.
- If a batch retries (timeout / backend error), report the retry and continue.
- If the UI does not show raw terminal output, summarize these batch events in plain language messages.

## Known Operational Caveat: Box / CloudStorage Files

If the source PPTX is stored in Box Cloud Storage (`~/Library/CloudStorage/...`) and is not fully available locally, Python may fail with:
- `TimeoutError`
- `zipfile.BadZipFile: File is not a zip file`

This can happen even when the file appears in Finder.

Recommended practice:
- Copy or move the source PPTX into a local working folder before running translation.
- Save the translated PPTX locally first.
- Then copy it back to cloud storage only if needed.

## Skill Files (Relevant)

- `scripts/pptx_translate_auto.py` (production script)
- `scripts/language_aliases.txt` (editable aliases/suffix codes)
- `glossary.json` (optional term glossary passed via `--glossary-json`)
- `references/playbook.md` (this document)

## Removed Legacy Scripts

These were removed and are no longer part of the workflow:
- `translate_pptx.py`
- `build_ru_safe.py`
- `pptx_safe_finalize.py`
- `pptx_translate_pipeline.py`
