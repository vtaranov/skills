---
name: pptx-translate
description: Translate PowerPoint (.pptx) files from English to a target language while preserving formatting, tables, and slide notes, using a safe text-run (a:t) XML replacement workflow. Use for one-shot PPTX translation with automatic translation backends (codex-cli or OpenAI API) and post-build validation.
---

# PPTX Translate

Use this skill when the user wants a `.pptx` translated from English into another language and the output must remain a valid PowerPoint file with preserved formatting.

## What To Run

Run the translation command outside the sandbox by default. Launch it with `python3 -u` so progress prints are flushed in real time. The translator backend may stall or fail inside the sandbox when it needs network/auth access.

Primary command (one-shot translation):

```bash
python3 -u scripts/pptx_translate_auto.py \
  --src "/path/source.pptx" \
  --target-lang "Slovak" \
  --backend auto \
  --verbose
```

Recommended iterative mode (cache + QC):

```bash
python3 -u scripts/pptx_translate_auto.py \
  --src "/path/source.pptx" \
  --target-lang "Slovak" \
  --out "/path/source_SK.pptx" \
  --cache-json "/path/source_sk_cache.json" \
  --qc-report "/path/source_sk_qc.json" \
  --backend auto \
  --verbose
```

## Config Files (Editable)

- `scripts/language_aliases.txt` (`alias=CODE`, one per line)
- Optional translation glossary JSON (pass via `--glossary-json`) for brand/product term handling

Adjust these when output suffixes or glossary terms need tuning. Do not patch the script first.

## Required Validation

After each run, check:

- `Replace mismatches: 0`
- `Post-check mismatches: 0`

If mismatches are non-zero, do not deliver the file.

## When To Read References

Read `references/playbook.md` when:

- PowerPoint shows `Repair` or cannot open the file
- cloud storage (Box/iCloud/etc.) causes `BadZipFile` or timeouts
- notes/long paragraphs look low-quality
- glossary/terminology behavior needs tuning for brand-heavy product descriptions
