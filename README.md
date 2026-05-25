# Skills

Personal AI assistant skills for Codex and Claude Code.

## Included

- `skills/pptx-translate` — translate PowerPoint `.pptx` files while preserving formatting, tables, and slide notes. Backend: OpenAI / codex-cli.

- `skills/claude-pptx-translate` — updated version for Claude Code. Supports Anthropic API, OpenAI API, and local models via Ollama (default: `qwen2.5:3b`). Includes resilient JSON error handling and automatic provider detection from environment variables.

