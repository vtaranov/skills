---
name: pptx-translate
description: Translate PowerPoint (.pptx) files from English to a target language while preserving formatting, tables, and slide notes, using a safe text-run (a:t) XML replacement workflow. Supports Anthropic and OpenAI APIs. Use for one-shot PPTX translation with post-build validation.
---

# PPTX Translate

Use this skill when the user wants a `.pptx` translated from English into another language and the output must remain a valid PowerPoint file with preserved formatting.

## Pre-flight: API Key Check

Before running the script, always check which API keys are available:

```bash
echo "ANTHROPIC_API_KEY: ${ANTHROPIC_API_KEY:+set}${ANTHROPIC_API_KEY:-not set}"
echo "OPENAI_API_KEY: ${OPENAI_API_KEY:+set}${OPENAI_API_KEY:-not set}"
```

Then:
- **Оба ключа найдены** → спроси: "Найдены ANTHROPIC_API_KEY и OPENAI_API_KEY. Какой использовать: Anthropic (Claude) или OpenAI (GPT)?"
- **Один ключ** → использовать автоматически, сообщить пользователю
- **Ни одного** → использовать Ollama (локально), сообщить пользователю: "API ключей не найдено — использую локальную модель Ollama (gemma4). Убедись, что Ollama запущена: `ollama serve`"

Pass the chosen provider via `--provider anthropic`, `--provider openai`, or `--provider ollama`.

## What To Run

Launch with `python3 -u` so progress prints are flushed in real time.

Primary command (one-shot translation):

```bash
python3 -u ~/.claude/skills/pptx-translate/scripts/pptx_translate_auto.py \
  --src "/path/source.pptx" \
  --target-lang "Slovak" \
  --provider anthropic \
  --verbose
```

Recommended iterative mode (cache + QC):

```bash
python3 -u ~/.claude/skills/pptx-translate/scripts/pptx_translate_auto.py \
  --src "/path/source.pptx" \
  --target-lang "Slovak" \
  --out "/path/source_SK.pptx" \
  --provider anthropic \
  --cache-json "/path/source_sk_cache.json" \
  --qc-report "/path/source_sk_qc.json" \
  --verbose
```

Default models:
- Anthropic: `claude-haiku-4-5-20251001` (override: `--model claude-sonnet-4-6`)
- OpenAI: `gpt-4o-mini` (override: `--model gpt-4o`)
- Ollama (local): `gemma4` (override: `--model qwen2.5:3b` и др.)

## Config Files (Editable)

- `~/.claude/skills/pptx-translate/scripts/language_aliases.txt` (`alias=CODE`, one per line)
- Optional translation glossary JSON (pass via `--glossary-json`) for brand/product term handling

Adjust these when output suffixes or glossary terms need tuning. Do not patch the script first.

## Required Validation

After each run, check:

- `Replace mismatches: 0`
- `Post-check mismatches: 0`

If mismatches are non-zero, do not deliver the file.

## When To Read References

Read `~/.claude/skills/pptx-translate/references/playbook.md` when:

- PowerPoint shows `Repair` or cannot open the file
- cloud storage (Box/iCloud/etc.) causes `BadZipFile` or timeouts
- notes/long paragraphs look low-quality
- glossary/terminology behavior needs tuning for brand-heavy product descriptions
