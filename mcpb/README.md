# pptlive MCPB bundle

This directory packages pptlive's built-in MCP server as an
[MCPB bundle](https://github.com/modelcontextprotocol/mcpb) (`.mcpb`) for
**one-click install** in Claude Desktop (Settings → Extensions).

It is **not** a new server. It is a thin packaging layer around the existing
`pptlive-mcp` console script (`pptlive.mcp.__main__:main`):

- `manifest.json` — bundle metadata and the `uv` server config. PowerPoint must
  be installed and running; the server drives whatever deck the user has open,
  so there is **no `user_config`** (no workspace folder, no toggles).
- `pyproject.toml` — declares the real published package as the dependency
  (`pptlive[mcp]`), plus a direct `mcp>=1.2,<2` cap. The `uv` runtime installs
  them on the user's machine at install time, so no code is bundled in the
  `.mcpb`.
- `uv.lock` — **generated, not checked in** (it is in `.gitignore`). It pins
  every dependency to an exact version and hash, so an installed bundle keeps
  running the versions it was released with instead of re-resolving against
  whatever PyPI serves that day. The release workflow writes it after the PyPI
  publish, because it has to pin the pptlive version that was just published.
- `src/server.py` — a stable entry file that just imports and calls `main()`.

**Windows only.** pptlive automates PowerPoint over COM (pywin32), so the
manifest's `compatibility.platforms` is `["win32"]`.

## Installing (for users)

1. Download `pptlive.mcpb` from the
   [latest release](https://github.com/thomas-villani/pptlive/releases/latest).
2. Open **Claude Desktop → Settings → Extensions**.
3. **Drag `pptlive.mcpb` onto the Extensions pane** (or use **Install
   Extension** / **Advanced** to browse for it).
4. The `ppt_read`, `ppt_edit`, `ppt_render`, `ppt_show`, and `ppt_batch` tools
   then appear under the **"+" → Connectors** panel, ready to use on the deck you
   have open in PowerPoint.

Requires a Claude Desktop build with MCPB `uv`-runtime support (late-2025 or
newer — the host manages Python and dependencies itself; no separate Python or
`uv` install needed) and network access on first launch (the runtime resolves
the locked dependencies from PyPI). As an alternative to the bundle, `pptlive
install-mcp` writes the same server entry straight into a client's config file.

## Rebuilding

```bash
npm install -g @anthropic-ai/mcpb   # one-time
uv lock                              # writes uv.lock; pins the newest pptlive on PyPI
mcpb validate manifest.json
mcpb pack . pptlive.mcpb             # from this dir (bare `mcpb pack` names it mcpb.mcpb)
```

Don't skip `uv lock`: a bundle packed without `uv.lock` still works, but it
resolves fresh on each install. A local `.venv/` that `uv` may create here is
excluded by `.mcpbignore`.

## Why `mcp` is capped below 2

The server imports `mcp.server.fastmcp`, which `mcp` 2.0 removed (FastMCP became
`MCPServer`). pptlive releases up to 0.9.0 declared an uncapped `mcp>=1.2`, so
their bundles broke on a fresh install once 2.0 shipped. The cap is repeated in
this `pyproject.toml` so the bundle is safe whichever pptlive release it pulls.

## Versioning

The `version` in `manifest.json` and `pyproject.toml` (and the `>=` dependency
pin) must stay in sync with the main package's version in the root
`pyproject.toml`. Bump all three together when releasing.
