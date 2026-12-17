# Contributing to outlook-desktop-mcp

## Branching Strategy

```text
feature/your-change → PR → preview → PR → main → auto-publish to PyPI
```

- **`main`** — stable, auto-publishes to PyPI and creates a GitHub release on every push (unless the HEAD commit message contains `[skip release]`). Never push directly.
- **`preview`** — integration testing branch. All PRs land here first.
- **Feature branches** — your working branches, created from `preview`.

## How to Contribute

1. **Fork** the repo to your GitHub account
2. **Clone** your fork locally
3. **Create a branch** from `preview`:

   ```bash
   git checkout preview
   git pull origin preview
   git checkout -b feature/my-change
   ```

4. **Make your changes**, commit, push to your fork
5. **Open a PR** into `preview` (not `main`)
6. Once reviewed and merged to `preview`, it will be tested there
7. Periodically, `preview` is merged into `main` which triggers a PyPI release

## Development Setup

Requires Python 3.13+; live integration tests also need Outlook running (Classic
Outlook on Windows, Outlook for Mac on macOS).

```bash
git clone https://github.com/YOUR-USERNAME/outlook-desktop-mcp.git
cd outlook-desktop-mcp
python -m venv .venv
# Windows: .venv\Scripts\activate | macOS/Linux: source .venv/bin/activate
pip install uv
uv sync
# Windows only:
python .venv\Scripts\pywin32_postinstall.py -install
```

## Testing

```bash
# Unit/protocol tests (no Outlook required)
uv run pytest

# Windows live COM validation (with Classic Outlook open)
outlook-desktop-mcp.cmd test
```

MCP protocol scripts (`tests/test_*_mcp.py`) are manual client checks against a
live Outlook session.

## Adding New Tools

1. Define the COM function that does the work (receives `outlook, namespace` as first args)
2. Add an `@mcp.tool()` async handler in `server.py` that calls `bridge.call(your_function, ...)`
3. Write a detailed docstring — this is what LLMs see during tool discovery
4. Add test coverage
5. Update the `instructions` string if adding a new capability category
