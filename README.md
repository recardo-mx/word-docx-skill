# Word / DOCX Skill

Give any AI agent the ability to create, fill, and analyze `.docx` files. Pure Python — no browser, no framework lock-in.

## Why

- **Zero-loss template filling** — string-level XML injection modifies only target cells; every other byte survives untouched (logos, headers, borders, fonts).
- **Raw OOXML access** — reads and writes `document.xml` directly, bypassing lossy high-level APIs.
- **Three clear paths** — CREATE (from scratch), FILL (template injection), ANALYZE (format extraction). Each with copy-paste-ready code.
- **Pitfall checklist** — the top 5 ways to silently corrupt a docx, up front.
- **Framework-agnostic** — works on any agent that can run Python.

## Install

```bash
pip install lxml python-docx
```

Then place `SKILL.md` in your agent's skills directory:

| Agent | Path |
|-------|------|
| Reasonix | `~/.reasonix/skills/word-docx/` |
| Codex | `~/.codex/skills/word-docx/` |
| Generic | `<DATA_DIR>/skills/word-docx/` |
