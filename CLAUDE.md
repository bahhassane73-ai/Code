# CLAUDE.md

This file provides guidance for AI assistants (Claude and others) working with this repository.

## Repository Overview

This is a newly initialized repository. Currently it contains only:

- `.gitignore` — Preconfigured to ignore ActionScript/Flash build artifacts (`.swf`, `.air`, `.ipa`, `.apk`) and IDE output directories (`bin-debug/`, `bin-release/`, `[Oo]bj/`, `[Bb]in/`, `.settings/`).
- `README.md` — Placeholder file with only a title.

No source code, build system, test suite, or application framework has been added yet.

## Git Conventions

- **Active development branch:** `claude/claude-md-mm0eu3c3mzz0e0m4-0TJ2G`
- **Main branch:** `master`
- Commit messages should be clear and descriptive, summarizing *what* changed and *why*.
- Feature and AI-assisted work should be done on branches prefixed with `claude/`.
- Always push with tracking: `git push -u origin <branch-name>`

## Current `.gitignore` Scope

The current `.gitignore` targets ActionScript/Flash/Flex (Adobe AIR) projects. If the project pivots to a different language or framework, update `.gitignore` accordingly using [gitignore.io](https://www.toptal.com/developers/gitignore) or GitHub's official templates.

## Adding a Project

When source code is added to this repository, update this file to document:

1. **Language & Runtime** — e.g., Python 3.11, Node.js 20, Java 21
2. **Framework** — e.g., React, FastAPI, Spring Boot, Rails
3. **Package Manager & Build System** — e.g., `npm`, `pip`/`uv`, `cargo`, `gradle`
4. **How to Install Dependencies** — the exact command(s) to run after cloning
5. **How to Run the Application** — the exact command(s) to start a dev server or run the app
6. **How to Run Tests** — the exact command(s), e.g., `pytest`, `npm test`, `cargo test`
7. **Environment Variables** — list required variables and where to find a `.env.example`
8. **Directory Structure** — a brief annotated tree of top-level directories

### Template for Future Sections

```
## Development Setup

### Prerequisites
- [runtime] >= [version]
- [tool] >= [version]

### Install
[install command]

### Run
[run command]

### Test
[test command]
```

## Coding Conventions (to be filled in)

Once code exists, document conventions here:

- **Naming** — file names, class names, function names
- **Formatting** — linter/formatter used, config location
- **Module structure** — how files are organized within `src/`
- **Error handling** — patterns used across the codebase
- **Testing** — unit vs integration, test file co-location or separate directory

## Notes for AI Assistants

- This repository is empty. Do not assume any language, framework, or toolchain unless the user specifies one or files are present.
- Before writing any code, confirm the intended language and framework with the user if not obvious.
- Prefer editing existing files over creating new ones.
- Do not add unnecessary dependencies, abstractions, or boilerplate beyond what is explicitly requested.
- Keep this `CLAUDE.md` up to date as the project evolves.
