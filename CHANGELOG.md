# Changelog

All notable changes to **pptlive** are documented here.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

Fixes from a Claude Desktop smoke test driving the MCP server (2026-12-14),
pinned live by `scripts/desktop_smoke_spike.py`.

### Fixed

- **A failed chart add no longer leaves an orphan chart.** `add_chart` /
  `shape_add kind="chart"` validated `categories` / `series` only *after*
  `AddChart2` had created the chart, so a malformed request raised but left a
  default-data chart behind (and its data grid could block the next chart add).
  The data is now validated before anything is created, and a data write that
  fails afterwards closes the workbook and deletes the half-built chart.
- **Deck-wide headers / footers now show on existing slides.** A master-scope
  `set_headers_footers` (and CLI `master set-footer` / `slide-number` /
  `set-date`) reported success while nothing changed on any slide: PowerPoint does
  not propagate a master change to existing slides, and new slides inherit from
  their *layout*. A master-scope set is now PowerPoint's "Apply to All" — master
  + every layout + every existing slide — and reports `applied_to_slides`.
  Title-layout slides are skipped when showing an element while "don't show on
  title slide" is set.
- **Shape reads no longer leak Office's "mixed" sentinel.** Placeholder / chart /
  SmartArt `line.weight` and `fill`/`line.transparency` read `-2147483648`; they
  are now `null`. An invisible or mixed fill/line also reports `color: null`
  instead of a meaningless `#FFFFFF` / `#000000`.
- **Master `headers_footers` read returned text for a hidden element** (e.g.
  today's date for a hidden date). Text is now `null` while hidden at both scopes.
- `add_chart` resolves the new chart by stable `Shape.Id`, so a chart captured by
  an empty content placeholder returns the right shape.

### Added

- `series` accepts a list of `{"name", "values"}` objects (the shape `chart read`
  returns, so a read round-trips into a write), and a malformed `series` now names
  the expected shape instead of `series 'name' value 'v' is not a number`.
- `apply_to_all` on `set_headers_footers` / the `HeadersFooters` setters (default
  on at master scope; `False` / CLI `--master-only` writes the master alone).
- `submitted` on the `ppt_batch` / `exec` summary, next to `count` (commands that
  ran), so a batch stopped on error is obvious.

### Changed

- **Behavior change:** a master-scope headers/footers set now also writes every
  layout and existing slide. Pass `apply_to_all=False` for the old behavior.

## [0.9.1] — 2026-12-11

A patch release for one breakage: the MCP server stopped starting on fresh
installs after `mcp` 2.0 shipped.

### Fixed

- **The MCP server failed to start on a fresh install** (the `.mcpb` bundle in
  Claude Desktop, or a new `pip install "pptlive[mcp]"`). The `[mcp]` extra
  declared an uncapped `mcp>=1.2`, and `mcp` 2.0 removed the `mcp.server.fastmcp`
  module the server imports (FastMCP was renamed to `MCPServer`), so the import
  raised `ModuleNotFoundError`. The extra is now `mcp>=1.2,<2`; the 1.x line is
  still maintained upstream. If you are stuck on an affected install, run
  `pip install "mcp<2"`; in Claude Desktop, replace the extension with the 0.9.1
  `pptlive.mcpb`.

### Changed

- **The `.mcpb` bundle now ships a `uv.lock`**, so an installed bundle runs the
  exact dependency versions it was released with rather than re-resolving on
  each user's machine. The release workflow generates the lock after the PyPI
  publish (it pins the just-published pptlive) and packs the bundle then. The
  bundle's own `pyproject.toml` repeats the `mcp<2` cap.

## [0.9.0] — 2026-08-31

Feedback round from a Claude Code session using pptlive in another project
(`notes.md`, 2026-08-27), the first authoring macro — the one-op slide — and the
**linter / regularizer foundation** (`spec-linter.md` steps 1–4 + all four front-ends).
Plus the **2026-08-31 live-testing round** (GitHub issues #48–#53; the three that
weren't already fixed on main are pinned by `scripts/gh_feedback_spike.py` and
fixed below).

### Fixed

- **An empty content placeholder captured `add_picture` — and the wrapper then
  returned the wrong shape** (#49). PowerPoint routes an inserted picture *into*
  the first empty content placeholder: `Shapes.Count` does not grow, the
  requested geometry is discarded for the placeholder frame, and — worse than
  reported — the "last shape by Count" resolution handed back an arbitrary
  unrelated shape. `add_picture` now resolves its return by stable `Shape.Id`
  (right shape, captured or not), re-applies any explicitly-passed geometry
  (deriving a missing `width`/`height` from the image aspect — post-capture
  writes stick, spike A5), and `is_picture` recognises a picture-filled
  placeholder (`PlaceholderFormat.ContainedType`), so `crop`/`crop_to_fit`/
  `set_picture` accept it instead of raising *"needs a picture shape, got
  placeholder"*. `_add_media` gets the same by-Id resolution. Filled
  placeholders don't capture — documented as the way to a free picture.
- **`media add` silently re-centered the icon when `--left`/`--top` was
  negative** (#50). `AddMediaObject2` re-centers a negative position mid-slide
  (spike B1) while a plain `Shape.Left/Top` write honors it (B2), so
  `add_audio`/`add_video` now re-apply the requested position after the insert —
  parking a hidden narration icon just off-canvas works, and a build script's
  geometry means what it says.
- **Any slide containing a table could not be read.** `slide.read()`,
  `shapes.list()`, and `geometry_report()` all died with *"The specified value
  is out of range" — HRESULT 0x80020009* on a table slide (reported via
  `slide geometry`, but every read path shares it). A table shape's `.Line`
  raises on `ForeColor.RGB`, and `_line_to_dict` read it unguarded while its
  sibling `_fill_to_dict` was already best-effort. Line reads are now per-property
  best-effort; a `.Line` that serves nothing reports `line: null`.

### Added

- **`set_paragraphs(..., autosize=)` — explicit sizes that survive autofit**
  (#53). A content placeholder defaults to shrink-on-overflow autofit, which
  **rewrites explicit `size=` values unevenly as the text lands** (spike C1: a
  deliberate 20/16 pt hierarchy came back 24/19/22/17/16) — and disabling
  autofit afterwards does *not* restore them (C3), which is why the workaround
  took three calls. The new kwarg (`"none"`/`"shape_to_fit_text"`/
  `"text_to_fit_shape"`, the `set_text_frame` choices) sets the frame's autofit
  mode **before** the text lands (C2 proves that ordering fixes it), on any
  whole-frame anchor (shape / cell / notes). Wired CLI (`set-paragraphs
  --autosize`) + MCP/exec (`set_paragraphs` `autosize`); the batch op also
  returns a non-fatal `warnings` entry when explicit sizes land under shrink
  autofit with no `autosize=` — the discoverability half.
- **The linter + formatting regularizer — `deck.lint()` / `deck.regularize()`.**
  The consistency audit + one-pass autofix from `spec-linter.md`, re-applied to
  PowerPoint's 2-D model: a deck has ~no named styles, so "consistency" is
  **mode across peers** (every title alike, every level-1 bullet alike, every title
  box in the same place — peers are the same placeholder on the same layout; a rule
  fires only with a clear ≥ 60 % dominant) plus **spatial regularity** over the
  shipped `geometry_report()`. `lint` is a pure read returning severity-ranked
  findings `{rule, kind, severity, slide, anchor_id, shapeid, message, fixable, fix,
  adds_content, observed, expected}` — `fix` is literally the `exec` op(s) that
  repair it, anchored by the drift-proof `shapeid:S:ID` (`para:S:N:P` for one
  bullet). `regularize` applies the fixable ones inside **one** `deck.edit` (one
  Ctrl-Z, view/Selection preserved); fixes write the dominant value back as direct
  formatting so a second pass applies nothing (idempotency is a test invariant, unit
  + live). Default rules: `title-font-consistent`, `body-font-consistent`,
  `title-position-consistent`, `mixed-runs-in-title` (report-only), `shape-off-slide`
  (report-only). Opt-in `alignment` cluster: `edge-alignment` (3 pt tolerance →
  `shape_align`), `placeholder-off-layout` (→ `shape_reset_layout`),
  `overlap-unintended` (report-only). `rules` selects by id / tag / `{"exclude"}`
  (an unknown name is a `ValueError`, never a silent no-op); `within` scopes
  emission to `slide:S` or one shape; `profile` (`pptlive.lint.json`, inline dict, or
  `LintProfile`) enables rules, sets tolerances / dominance, overrides severities;
  the `adds_content` gate withholds content-changing fixes into `deferred` unless
  `allow_content`. Library + CLI (`lint`, `regularize [--dry-run] [--allow-content]`,
  `--rule/--exclude/--within/--profile`) + `exec` op `regularize` (a write op riding
  the batch's one undo entry) + MCP (`ppt_read` `lint`, `ppt_edit` `regularize`) +
  both SKILL guides + docs. Verified live end-to-end (`scripts/lint_live_check.py`).
- **`anchor.format_info()` — the format probe.** The read mirror of `format_text` /
  `format_paragraph`: every font / paragraph field as `{value, baseline, override}`,
  where `baseline` is what the placeholder's **layout** placeholder (falling back to
  the master text style at that indent level) would render, `cascade` names the rung,
  and `mixed` lists the fields that vary across runs. A free textbox / cell / notes
  body has no cascade (`baseline` / `override` null). The
  `scripts/lint_cascade_spike.py` finding that shaped it: the layout — not the master
  — is the right baseline (a title slide's `ctrtitle` is 60 pt on the layout vs the
  master's 44), and an untouched slide placeholder reads exactly its layout's values.
  CLI `read format --anchor-id`, MCP `ppt_read` `format_info`.
- **The one-op slide — `slides.add(title=, body=, content=, notes=)`.** The
  authoring macro: layout + every placeholder's text + speaker notes in a single
  call (one Ctrl-Z), so "add, look up the index, write the title, write the
  bullets, set the notes" collapses to one round-trip. A value is a string
  (`\n` starts a paragraph) or a `set_paragraphs` item list (the safe bullet
  path, all formatting keys); `content` takes any placeholder address without
  the `ph:S:` prefix (`{"body:1": …, "body:2": …}` for a Two Content slide,
  `"subtitle"` on a title slide); `title=`/`body=` are shorthand. Every key is
  resolved before anything is written, so an unknown / ambiguous placeholder
  raises with the slide added but untouched. `placeholders=` geometry is applied
  first so autofit sees the final box. Library + CLI (`slide add --title/--body
  (repeatable)/--content JSON/--notes`) + MCP / `exec` (`slide_add` gains
  `title`/`body`/`content`/`notes`; echoes `content` → anchor map + `shapes`).
- **`render` on `slide_add`** — MCP `ppt_edit(op="slide_add", render=true)`
  returns the new slide as an inline image alongside the JSON (the "look" step
  folded into the add, at the same legible width `slide_image` embeds at); CLI
  `slide add --render PATH` writes the PNG and echoes it as `image`. `ppt_batch`
  deliberately stays JSON-only — follow a batch with one `deck_snapshot`.
- **`ph:S:KIND:N` — ordinal placeholder addressing.** The Nth (1-based, z-order)
  placeholder of a kind, ranked best-preference type first: on a Two Content /
  Comparison slide `ph:S:body:1` is the left column and `ph:S:body:2` the right,
  so the `slide.read()` + name-filter dance around the `ph:S:body` ambiguity error
  is gone. Library (`slide.placeholder(kind, ordinal)`, `PlaceholderShape.ordinal`)
  + `anchor_by_id` (so every CLI/MCP anchor field takes it). The ambiguity error
  now names the ordinal form. Out-of-range → `AnchorNotFoundError` (exit 2).
- **`add_table(cols=)`** accepted as an alias for `columns=` — the CLI `--cols` /
  MCP `cols` spelling, so an agent moving between front-ends stops guessing.
  Both → `ValueError`.

### Docs

- Python guide spells out the exact `add_table` / `add_chart` / `Table.set_fill` /
  `Table.set_border` signatures (the kwarg names differ from the CLI flags;
  `set_border` is keyword-only).
- Both guides warn that a **`title_only`** title placeholder's default box runs
  to ≈ 133 pt on a 16:9 deck, so content at top ≈ 95 overlaps it — start at
  ≥ 144 or pass `placeholders={"title": {"height": 60}}` on `slides.add`.

## [0.8.0] — 2026-08-03

### Added

**Picture crop — `Shape.crop` + `Shape.crop_to_fit`.** The Claude Code authoring
review's one feature request. Without it, a full-bleed picture meant oversizing
the image and letting it hang off the slide edge — which permanently poisons
`geometry_report`'s `off_slide` flag, so the cheapest pre-render lint stops being
trustworthy. That was the real cost, not the pixels.

- **`Shape.crop(*, left=, right=, top=, bottom=)`** — the raw primitive, 1:1 with
  `PictureFormat.Crop*`: points off each named edge (`0` un-crops one), and only
  the edges passed are touched. Returns `{crop, geometry}`. Documented footgun:
  **cropping shrinks the shape box** (300 pt cropped 75 pt → 225 pt) rather than
  letterboxing inside it, so it alone won't hold a layout slot.
- **`Shape.crop_to_fit(*, left=, top=, width=, height=, fit="cover")`** — the verb
  the review actually wanted. `fit="cover"` fills the box **exactly** and
  centre-crops the overflow (the full-bleed move, with the picture staying *on*
  the slide); `fit="contain"` shrinks the whole picture to fit and centres it,
  letterboxed. Each box argument defaults to the picture's current geometry, and
  existing crops are cleared first, so re-fitting never compounds. The picture's
  aspect is never stretched.
- **Shape reads carry `crop`** for a cropped picture (omitted otherwise) — a crop
  is invisible in a structured read without it, since it shrinks the box and
  `geometry` alone would show an unexplained smaller picture.
- Wired **library + CLI (`shape crop`, `shape crop-to-fit --fit`) + MCP
  (`shape_crop` / `shape_crop_to_fit`) + docs + both SKILL guides + tests**.

**The crop unit was the whole problem, and a second spike settled it.**
`scripts/crop_spike.py` had cropped a picture at its *native* size, where "points
of the original picture" and "points of the displayed shape" are numerically
identical — so it could not tell them apart, the same blind spot as validating a
constant against its own echo. `scripts/crop_fit_spike.py` resizes the picture
first, making a wrong answer produce a *different* number, and found:

- A crop point is a point of the **original picture** (`CropLeft = 75` on a
  half-scale picture removed **37.5** display points). `crop_to_fit` therefore
  *measures* the display-to-crop ratio at runtime rather than assuming it.
- **`Crop.PictureWidth` is a different unit — display points** (150.00 for that
  same 300 pt original). This spike's first run asserted otherwise and **failed,
  catching a real bug**: `crop`'s over-crop guard compared the requested crop
  (original points) against `PictureWidth` (display points), so it would have
  rejected valid crops on a shrunk picture and allowed a shape-destroying one on
  an enlarged picture. The guard now converts through the measured scale, and the
  probe it uses restores the caller's existing crop instead of zeroing the edge it
  borrowed. The fake COM was corrected to reproduce the mismatch, so the unit
  tests now pin it too.
- Cover-fit was verified with **pixel evidence**, not an echo: a four-stripe
  square source into a 2:1 box lost the top and bottom stripes and kept the left
  and right ones — a transposed axis shows the opposite pair.

**Text-frame control — the setter half of `text_frame_status`.** The one real API
gap in the Claude Code authoring review: `text_frame_status()` reported
`overflow_risk: "possible"`, autofit mode, wrap, and margins, but nothing could
*act* on any of it, so precise layout meant dropping to the `.com` escape hatch on
the very first helper. Now:

- **`Shape.set_text_frame(autosize=, word_wrap=, vertical_anchor=, margins=,
  margin_left=, margin_right=, margin_top=, margin_bottom=)`** — returns the
  resulting `TextFrameStatus`. `margins` sets all four edges; a per-edge
  `margin_*` then overrides that edge, so `margins=0, margin_left=12` is a
  well-defined "flush except the left gutter". An unknown autosize/anchor name, a
  negative margin, or an empty call is a `ValueError` **before any COM**, so a bad
  request never half-applies.
- **The same knobs on `add_textbox()` and `add_shape()`**, so a box can be created
  already pinned. This is the headline footgun: **a new text box autosizes to its
  text, so a `height` you pass is advisory** until you also pass `autosize="none"`
   — the reported cause of drifting layouts. `margins=0` is the companion move,
  since PowerPoint's 0.1 in (7.2 pt) inner margins silently eat padding math.
- **`TextFrameStatus` gained `vertical_anchor`**, so the read reports every field
  the setter writes.
- **Constants: `MsoVerticalAnchor` + `vertical_anchor_for`/`vertical_anchor_name`/
  `VERTICAL_ANCHOR_CHOICES`, and `autosize_for`/`AUTOSIZE_CHOICES`** (`MsoAutoSize`
  had a name-reader but no coercer). Aliases: `"off"`→none, `"grow"`→
  shape_to_fit_text, `"shrink"`→text_to_fit_shape, `"center"`→middle.
  `MsoVerticalAnchor` was read **off the typelib's enum record**, not the merged
  constant namespace — there `msoAnchorNone` (1) and `msoAnchorCenter` (2) belong
  to an unrelated Office enum and collide with `msoAnchorTop` /
  `msoAnchorTopBaseline`. Transcribing from the flat namespace would have aimed
  `"top"` at the wrong enum's member; all six members are pinned in
  `test_typelib_parity.py`.
- **Creation applies the frame *before* the text.** A new box autofits, so text
  written first resizes it and a later `autosize="none"` merely pins the
  already-wrong height. `scripts/text_frame_setter_spike.py` caught this live: a
  40 pt box arrived at **29.1 pt**.
- **Documented caveat:** turning autofit back *on* does **not** retroactively
  re-fit an existing frame — PowerPoint applies autofit as text is laid out, so a
  frame written while autofit was off keeps its size even after the mode changes
  and the text is rewritten. Set the mode before the text lands. The same spike
  measured the drift `autosize="none"` prevents: a 40 pt box holding a long
  paragraph grows to **312.6 pt** under the default autofit.
- Wired CLI (`shape set-text-frame`, plus `--autosize`/`--wrap`/
  `--vertical-anchor`/`--margins` on `shape add --kind textbox|shape`) + MCP
  (`ppt_edit` op `shape_set_text_frame`, and the same fields on `shape_add`) +
  `docs/cli.md` / `docs/python-api.md` / `docs/mcp.md` / README + both SKILL guides
  + tests.

**`set_paragraphs` item keys are documented exhaustively — and validated.** A
Claude Code authoring review reported the key list trailing off in `...` on both
help pages, so it wasn't clear whether `color` and `font` were supported. They
always were: the reviewer set structure via `set_paragraphs` and then looped
`paragraph(i).format_text(...)` defensively, at 2–3× the COM round-trips, for
nothing.

- **The complete 16-key table** — `text` (required) · `list_type` · `bullet_char` ·
  `alignment` · `indent_level` · `space_before`/`space_after` (points) ·
  `space_before_lines`/`space_after_lines` (multiples) · `line_spacing` (a
  multiple) · `line_spacing_points` (exact points) · `force` ·
  `bold`/`italic`/`underline` · `size` · `font` · `color` — now ships in the
  `Anchor.set_paragraphs` docstring, `docs/cli.md`, `docs/python-api.md`, the MCP
  `ppt_edit` tool description, the `set-paragraphs --help` text, and **both** SKILL
  guides. Exported as `pptlive.PARAGRAPH_ITEM_KEYS` (the single source of truth the
  docs and the error message quote).
- **An unknown key is now a `ValueError`** naming the valid ones, instead of being
  silently dropped by `dict(item)`. A typo'd `"colour"` used to return an unstyled
  paragraph with no signal at all — the worst failure mode for an agent that can't
  see the slide. Clean exit 1 at the CLI / `invalid_args` at MCP, before any COM.
- The Python SKILL guide's own example demonstrated the anti-pattern (a
  `set_paragraphs` call followed by a `format_text` loop); it now sets font and
  structure in the one pass.

**`ShapeCollection.add_shape(..., text=...)`** — parity with `add_textbox`, which
has taken `text` since v0.2. The CLI's `shape add --kind shape --text` and the
batch `shape_add` op were both hand-rolling `add_shape(...)` + `set_text(...)`
afterwards; both now just pass `text=` through. Reported as a CLI/Python surface
asymmetry in the same review.

**Shape arrangement + text-run-level hyperlinks.** Two roadmap items shipped
together, each pre-proven live by a net-zero spike
(`scripts/arrangement_spike.py`, `scripts/run_link_spike.py`) and re-verified
end-to-end by a net-zero wrapper smoke (align/distribute/connector/group/ungroup +
run-link set/read/remove on a temp slide). Library + CLI + MCP + both SKILL guides
+ tests (948 green).

- **Arrange shapes.** `ShapeCollection.group(shapes)` (returns the new group as a
  drift-proof `ShapeById`; members keep their ids, echoed as `group_item_ids`),
  `Shape.ungroup()` (returns the freed members as `ShapeById` handles — the spike
  confirmed they keep their **original** ids, no identity churn),
  `ShapeCollection.align(shapes, how, *, relative_to="slide")` and
  `distribute(shapes, how, *, relative_to=)` over `ShapeRange.Align`/`.Distribute`
  (`how` = left/center/right/top/middle/bottom · horizontal/vertical).
- **Connectors.** `ShapeCollection.add_connector(connector_type="straight", *, begin=,
  end=, begin_site=1, end_site=1, left/top/width/height)` — the **attached** form glues
  both ends to shapes via `ConnectorFormat.BeginConnect`/`EndConnect` +
  `RerouteConnections` so the line follows them (requested sites are advisory —
  reroute re-picks the shortest); a **geometry** form draws a free-floating line.
  Shape reads gained a `connector` field (`{type, begin_shape_id, end_shape_id}`).
- **Text-run-level hyperlinks.** `Anchor.set_link(text=|start=/length=, url=|slide=,
  screen_tip=)`, `remove_link(...)` (a span, or all links when none given), and
  `links()` on the `Anchor` base — so a whole-shape anchor, a `Paragraph`, a `Cell`,
  and `Notes` all carry them — over `TextRange.Characters(...).ActionSettings(
  ppMouseClick).Hyperlink`. Address a span by literal substring (fuzzy, an ambiguous
  match raises `AmbiguousMatchError`) or explicit 0-based offset. Paragraph and shape
  reads gained a `links` array.
- **Constants.** `MsoAlignCmd`/`align_cmd_for`/`ALIGN_CHOICES`,
  `MsoDistributeCmd`/`distribute_cmd_for`/`DISTRIBUTE_CHOICES`,
  `MsoConnectorType`/`connector_type_for`/`connector_type_name`/`CONNECTOR_CHOICES`,
  and `relative_to_for`/`RELATIVE_TO_CHOICES`.
- **Front-ends.** CLI `shape group`/`ungroup`/`align`/`distribute`/`connect` and a
  new top-level `link` group (`set`/`remove`/`list`); MCP `ppt_edit`
  `shape_group`/`shape_ungroup`/`shape_align`/`shape_distribute`/
  `shape_add_connector`/`link_set`/`link_remove` and `ppt_read` `links`. The
  shape-level `_slide_jump_subaddress` was factored into the shared
  `_anchors.slide_jump_subaddress` reused by both the shape and run-link verbs.

**v1.7 — media + narrated-video export.** The highest-ceiling remaining tier: an
agent can build a deck, add per-slide audio/video narration, auto-pace each slide
to its clip, and export a finished MP4 — end to end. The whole chain was pre-proven
live by `scripts/media_video_spike.py` (net-zero); this ships it across library +
CLI + MCP + both SKILL guides, and the shipped wrappers were re-verified live
(audio inserted + paced, a real MP4 exported, net-zero).

- **Insert media.** `Slide.add_audio(path, *, left=None, top=None, width=None,
  height=None, link=False, autoplay=True, hide_icon=True, pace_slide=True,
  alt_text=None)` and `Slide.add_video(...)` (no `hide_icon` — a video stays
  visible), thin delegations to `ShapeCollection.add_audio` / `add_video` over
  `Shapes.AddMediaObject2`. Embeds by default (`link=True` keeps the file on disk);
  `autoplay` → `PlaySettings.PlayOnEntry`, `hide_icon` → `HideWhileNotPlaying`, and
  `pace_slide` reads `MediaFormat.Length` and **reuses the shipped
  `Slide.set_transition(advance_after=…)`** to auto-advance the slide to the clip
  length (so an exported video paces itself to the narration). `FileNotFoundError`
  before any COM for a missing path.
- **Media reads.** `Shape.has_media` (gate on `Shape.Type == msoMedia`) +
  `Shape.media`; every shape listing now carries `has_media` and, for a media
  shape, a `media` sub-dict `{type: sound|movie, length_s, start_s, end_s, muted,
  volume, autoplay}` (each field read defensively; `start_s`/`end_s` are the trim
  window in seconds).
- **Media playback controls (long-tail).** `Shape.set_media_playback(*, muted=None,
  volume=None, start=None, end=None)` sets an existing audio/video clip's mute,
  volume (`0.0-1.0`), and **trim** window (`start`/`end` in *seconds* — omit an edge
  to keep it), over `MediaFormat.Muted`/`.Volume`/`.StartPoint`/`.EndPoint`. Values
  are validated up front (volume in `[0, 1]`; `0 <= start < end <= length`) so a bad
  request is a clean `ValueError` before any COM, rather than PowerPoint's opaque
  "Illegal value." A net-zero spike (`scripts/media_longtail_spike.py`) pinned the
  round-trips and confirmed the trim-order gotcha (set `[0, end]` before pulling
  `StartPoint` in, so the pair is never transiently invalid). CLI `media set
  --anchor-id … [--muted|--no-muted] [--volume] [--start] [--end]`; MCP `ppt_edit`
  op `media_set` (`muted`/`volume`/`trim_start`/`trim_end`). *Poster frames,
  bookmarks, and video styling stay deferred — `MediaFormat.SetDisplayPicture` does
  not marshal under the late-bound `_com` dispatch (the `ExportAsFixedFormat`-class
  problem).*
- **Export video.** `deck.export_video(path, *, use_timings=True,
  default_slide_duration=5, resolution=720, fps=30, quality=85, wait=True,
  timeout=600)` over `Presentation.CreateVideo` — pptlive's **first async COM
  operation**. A **read** (no rebind, dirty flag preserved, like `export_pdf`), so
  no `edit()` fence. **Blocks by default**, polling `CreateVideoStatus` to
  `done`/`failed` (or raising `VideoExportError` on failure / `timeout`); returns a
  `VideoExportResult` `{ok, path, status, status_code}`. With `wait=False` it
  returns the in-flight status immediately — poll `deck.video_status()` until
  `done`. New `PpMediaType` / `PpMediaTaskStatus` constants and a
  `VideoExportError` (exit 1).
- **Front-ends.** CLI: a dedicated `media` group (`media add --kind audio|video`)
  plus top-level `export-video PATH` and `video-status`. MCP: `ppt_edit` op
  `media_add`, `ppt_render` ops `export_video` / `video_status` (mp4 is never
  mis-embedded as an image). Both flow through `ppt_batch` via the shared cores.

**Non-coder onboarding round (2026-07-22 audit).** The docs funnel for "I just
want Claude to drive my PowerPoint" users, rebuilt after a five-reviewer audit:

- **`docs/mcp.md` restructured around three install options, easiest first** —
  the one-click `.mcpb` bundle (drag into Claude Desktop → Extensions), then
  `pptlive install-mcp` (PATH-independent `uvx` entry), then manual JSON — plus
  explicit prerequisites up top and a plain-language **Troubleshooting** section
  (tools don't appear / `not_running` / `uvx` not found / first-launch network /
  Claude Desktop logs). The README's MCP section now leads with the bundle too.
- **A "Use with Claude" card on the docs homepage** and early "you don't need
  Python" pointers in the README and getting-started — the MCP path no longer
  hides below ~250 lines of Python.
- **`examples/python/04_finish_and_export.py`** — a finishing-pass example for
  the output tier: `find_replace`, `snapshot(out=…)`, `save_as`, `export_pdf`.
- **`docs/cli.md` gains the missing commands**: `slide set-transition` /
  `set-background`, `shape set-link` / `remove-link`, and an "Agent setup"
  section for `llm-help` / `install-skill` / `install-mcp`.
- **`docs/python-api.md` gains the missing public symbols** — the whole review-
  comments feature (`Comment` / `CommentCollection`) plus `ShapeById`,
  `TextFrameStatus`, and `ReplaceVerificationError`.

### Fixed

- **Every canonical autosize / vertical-anchor name was rejected** on first
  implementation: the lookup keys were spelled with underscores, but
  `_normalize_name` strips non-alphanumerics, so `autosize="shape_to_fit_text"`
  raised *"unknown autosize; expected one of: none, shape_to_fit_text, …"* —
  listing the very name it had just refused. Only the single-word aliases
  (`"off"`/`"grow"`/`"shrink"`) worked. Caught by the live spike, not the unit
  suite, which had only exercised aliases; `test_every_advertised_choice_coerces`
  now asserts every advertised name round-trips through its coercer.

**Release-prep sweep — five small honesty bugs.** Each one had the same shape: a
call reported success while doing something other than what it said.

- **`export_video(default_slide_duration=2.5)` silently became `2`.**
  `CreateVideo`'s parameter is an integer, so a fractional value was truncated
  without a word. It is now typed `int` and a fractional value is **rejected**
  rather than quietly rounded — `int()` coercion was also removed from the batch
  layer so it can't re-introduce the truncation one level down. A non-positive
  duration is now rejected too, matching the sibling `resolution`/`fps`/`quality`
  guards.
- **A 0-length media clip read back as `length_s: None`.** The guard was a
  truthiness test (`if length_ms`) while `start_s`/`end_s` right beside it
  correctly used `is not None`, so "the clip is zero seconds" was indistinguishable
  from "the property didn't read".
- **`remove_link` always returned `1` for a targeted span**, even when that span
  carried no link — so a typo'd `text=` reported success. It now returns how many
  links were actually there (`0` when none, and no `Delete` is issued), and clears
  per-link rather than with one blanket `Delete` over the caller's span, which
  makes the count provably equal to what was removed.
- **`media add --hide-icon` was silently ignored for `--kind video`.** A video has
  no icon to hide, so the flag had nothing to act on; it now errors (CLI
  `UsageError` / MCP `invalid_args`) instead of accepting a flag that does nothing.
  The flag's default became tri-state so "passed" can be told from "left alone".
- **Chart data writes could fail on an already-dead Excel server.**
  `Workbook.Close()` runs *after* the cells and `SetSourceData` have landed, but
  PowerPoint's embedded-Excel server can vanish during teardown (`0x800706BA`
  RPC_S_SERVER_UNAVAILABLE) — deliberately not a busy HRESULT, so it surfaced as a
  hard `ComError` on an otherwise-successful write, intermittently reddening the
  chart smoke test. The close is now best-effort; the existing `_reflects_data`
  verification remains the authority on whether the write committed.

**Four wrong COM constants, found by a new typelib-parity test.** `constants.py` is
hand-transcribed, and neither the unit suite (the fake COM mirrors whatever the enum
says) nor a round-trip spike (the wrong id round-trips *perfectly*) can catch a wrong
value. `tests/test_typelib_parity.py` now pins every enum against the live
Office/PowerPoint/Excel **type libraries**, and found these on its first run:

- **`shape align` aligned the wrong edge — every `how` was off by one.**
  `MsoAlignCmd` shipped 1-based; the Office enum is **0-based**. So `left` aligned
  *centers*, `center` aligned *rights*, `right` aligned **tops** (a horizontal request
  moving shapes vertically), and `bottom` sent an out-of-range `6` that failed
  outright. Verified live, with a negative control: under the old enum, aligning three
  different-width shapes `left` leaves three *different* left edges. Now covered by a
  live smoke test (`test_align_uses_the_real_office_enum`). `MsoDistributeCmd` and
  `MsoConnectorType` were correct and are unchanged.
- **`shape animate` played the wrong animation — 7 of the 10 curated effects.**
  `"zoom"` sent `31`, which is PowerPoint's `GrowAndTurn`; `"wipe"` sent `EaseIn`;
  `"grow_turn"` sent `RandomBars`; and `float_in` / `split` / `swivel` / `wheel` were
  likewise shifted. (`appear` / `fly_in` / `fade` were correct.) Corrected against the
  **PowerPoint** typelib — `msoAnimEffect*` lives there, not in the Office one,
  despite the `mso` prefix. `float_in` now maps to `msoAnimEffectFloat` (30).
  *Behavior change:* a deck built with the old (wrong) effect names will animate
  differently — correctly — after upgrading. Shipped in v0.10; not a 0.7.0 regression.
- **`text_frame_status` reported the opposite autofit mode.** `MsoAutoSize`'s
  `SHAPE_TO_FIT_TEXT` / `TEXT_TO_FIT_SHAPE` were swapped (the typelib has
  `msoAutoSizeShapeToFitText=1`), and `MIXED` was `-1` rather than the real `-2`, so a
  genuinely mixed frame read back as `"autosize:-2"` instead of `"mixed"`. Read-only:
  nothing *sets* AutoSize, and `overflow_risk` treats both modes alike, so only the
  reported name was wrong.
- **Two latent constants corrected.** `PpViewType.NOTES_PAGE` was `5`
  (`ppViewNotesMaster`) and `PpSlideLayout.TWO_COLUMN_TEXT` was `4` (`ppLayoutTable`).
  Neither is reachable from the current API — fixed before they could be wired up.

- **`add_audio` / `add_video` no longer silently drop `autoplay` / `hide_icon`.**
  The `PlaySettings` write was wrapped in a bare `except: pass`, so if it failed the
  clip was inserted but the requested auto-play was silently dropped — which would
  quietly break the narrate → auto-advance → `export_video` flow (`autoplay`
  defaults `True`). The write now surfaces a failure instead of swallowing it
  (verified live: real media objects expose `PlaySettings`, so the happy path is
  unchanged).
- **CLI renders a missing-file error cleanly instead of a traceback.** `shape
  set-picture` / `picture-fill` / `add --kind picture` and `media add` raise
  `FileNotFoundError` (an `OSError`), which the top-level CLI boundary didn't catch —
  it escaped as a raw traceback (exit code was still 1). It's now a clean `error: …`
  line, matching the MCP boundary.
- **CLI `--text "Intro\nDemo\nQ&A"` now really makes three paragraphs.** The help
  always promised "embed \n for paragraphs", but PowerShell/cmd pass a *literal*
  backslash-n and the CLI never decoded it — the deck got one paragraph with a
  visible `\n`. `write` / `replace` / `insert` `--text` now decode `\n` `\r` `\t`
  (and `\\` for a literal backslash) in a single left-to-right pass; search
  inputs (`find --text`, `replace --find`) stay verbatim. (wordlive has the same
  latent bug — backport candidate.)
- **`pptlive-mcp` without the `[mcp]` extra exits cleanly with the install hint**
  (`pip install "pptlive[mcp]"`) instead of dumping a raw `ModuleNotFoundError` —
  the import guard `pptlive.mcp`'s docstring always claimed. New
  `tests/test_mcp_import_guard.py`.
- **Docs accuracy sweep (audit findings).** `docs/mcp.md`'s `ppt_batch` example
  was hard-broken (`"tool": "ppt_edit"` + args nested under `"params"` — the real
  contract is flat with short tool names); the stated Python floor was 3.10+ in
  `getting-started.md` and `mcpb/manifest.json` (real floor: 3.11); the tutorial's
  snapshot step printed `None` paths (no `out=`); `design.md` claimed transitions
  and animations were still deferred (both shipped) and its roadmap was rebuilt
  from `roadmap.md`; `errors.md` was missing `VideoExportError` /
  `ReplaceVerificationError` / `BatchOpError` and the two `RPC_S_*` busy
  HRESULTs; `cli.md` named a nonexistent `shape set-hyperlink` (real: `shape
  set-link`); the README's relative `mcpb/` link 404'd on the docs site;
  `examples/02_build_a_deck.py` re-found its chart by z-order index (landing on
  the title placeholder, silently skipping its own round-trip check) — it now
  keeps the returned handle, per the library's own guidance. Exit-code 3 glosses
  unified on "busy / modal dialog" (a running slide show does *not* block edits
  — the 2026-05-28 spike; CLAUDE.md's taxonomy line was the stale one).

### Changed

- **Validate before COM in `export_video` and `set_transition`.** `export_video`
  now rejects a non-positive `resolution`/`fps` or an out-of-range `quality` (0–100),
  and `set_transition` rejects a negative `duration`/`advance_after` (0 stays valid),
  with a clean `ValueError` before any COM call instead of a confusing raw COM error.
- **The MCP `media_set` docstring named parameters that don't exist.** It documented
  the trim window as `start` / `end`, but the tool's params are `trim_start` /
  `trim_end` — and `start` / `end` *do* exist on `ppt_edit` as unrelated things (the
  link-span offset and a connector's end shape), so a model following the docstring
  got a type error or `invalid_args` naming params it was never told about. The CLI
  was unaffected.
- **Docs: the MCP op tables are complete again.** `README.md` was missing **28** of
  the 103 dispatchable ops and `docs/mcp.md` **15** — drift that had accumulated over
  two releases (v0.7.0's `table_set_fill` / `shape_set_picture` /
  `smartart_format_node` / … were never documented either). `docs/cli.md` gained the
  `shape group`/`ungroup`/`align`/`distribute`/`connect` subsections, a `link`
  section, and `media set`; the `media` field list in `cli.md` / `cookbook.md` /
  `python-api.md` now includes `start_s` / `end_s`.
- **Docs prose caught up with the shipped verbs.** `docs/python-api.md`'s Shapes
  intro now covers arrangement (`group`/`ungroup`/`align`/`distribute`/
  `add_connector`) and points at text-frame control; its Anchors intro covers
  run-level hyperlinks (`set_link`/`remove_link`/`links`) and how they differ from
  the whole-shape `set_hyperlink`. Two broken in-page links in `docs/cli.md` were
  repaired.

### Internal

- **Repo tidy for the release.** The session artifacts `issues.md` and
  `claude-desktop-feedback-18Jun2026.md` moved from the repo root into
  `docs/reviews/`, and `docs/reviews/` is now excluded from the published MkDocs
  site — internal audit notes, not product documentation, so they no longer sit in
  the build as permanent "not in nav" warnings. Four spike scripts that
  `ruff format --check` would have rewritten are formatted, so the `ruff format .`
  that `CLAUDE.md` tells contributors to run no longer produces surprise diffs.

- **Two parity tests that make this class of drift impossible to ship again.**
  `tests/test_typelib_parity.py` pins every `constants.py` enum to the live Office
  type libraries (19 mapped; the other 17 are listed with a reason, and a companion
  test fails if a new enum is neither mapped nor excused — so "unchecked" can't look
  like "passing"). `tests/test_docs_parity.py` fails if any `_batch.py` op is absent
  from `README.md` / `docs/mcp.md`, matching on the backticked form so prose words
  like "write" or "format" don't count as documentation. Both need no PowerPoint
  window; the typelib check reads the type library, not a running app (~0.5s).

## [0.7.0] — 2026-06-23

### Added

A **post-creation edit-surface** round — an audit of what can be *restyled* after
creation (vs. wordlive's delete-and-recreate habit), each item pinned against live
PowerPoint by a net-zero spike before hardening, and shipped across library + CLI +
MCP + both SKILL guides.

- **Table cell styling.** `Table.set_fill(fill, *, rows=None, cols=None,
  transparency=None)` (solid cell shading, or `fill="none"` to clear) and
  `Table.set_border(*, color=None, weight=None, dash=None, edges="all", rows=None,
  cols=None, visible=None)`, both **row/column-wise** — `rows`/`cols` are `None`
  (whole axis) / an int (one) / a list (several) and the *intersection* is styled
  (so `rows=1` shades the header row, `cols=2` a column, both `None` the whole
  table). `Cell.set_fill` / `Cell.set_border` are thin per-cell delegations. The
  round **overturns a prior assumption**: a `scripts/cell_style_spike.py` probe
  proved PowerPoint's COM *does* expose cell fill (`Cell.Shape.Fill`) and borders
  (`Cell.Borders(index)`) — both round-trip — so cell shading is not a COM dead-end
  after all. The `Borders(index)` edge order (1 top / 2 left / 3 bottom / 4 right /
  5 diag-down / 6 diag-up) was pinned **visually** (`scripts/cell_border_map_spike.py`)
  and lives as `constants.border_edges_for` (`"all"` = the four sides; diagonals
  opt-in by name). `Table.read()` cells now echo `fill` (theme-sentinel-guarded →
  `null`, never a wrong `#000000`) — with the honest caveat that a default table
  *style* writes a real per-cell banded RGB, so a fresh untouched cell reads back
  that style color, not `null` (no COM flag separates a direct cell fill from a
  style-cascaded one — it's OOXML-only; the read reports the effective rendered
  fill). CLI `table set-fill` / `set-border` (`--rows`/`--cols` take `1` or `1,3`);
  MCP `ppt_edit` ops `table_set_fill` / `table_set_border`.
- **Re-source a picture in place.** `Shape.set_picture(path, *, alt_text=None)`
  swaps an existing **picture's** image, **preserving position / size / rotation /
  name / alt text / z-order slot** — no wordlive delete-then-recreate dance. A
  `scripts/set_picture_spike.py` probe settled the mechanism: PowerPoint's COM has
  **no in-place image swap** for a picture shape (`Fill.UserPicture` fills *behind*
  the unchanged raster), so `set_picture` is a delete + re-insert that copies
  everything addressable, handling the three pitfalls the spike pinned — pictures
  default to **locked aspect** (copy the box with `LockAspectRatio` off, else
  width/height snap to the new image's ratio), the delete **drifts z-order**
  (re-resolve by stable `Shape.Id`, never an index), and the old **z-order slot** is
  restored by send-to-back-then-step-forward. Two honest caveats: the picture gets a
  **new `Shape.Id`** (so a fresh `ShapeById` handle is returned — the old wrapper is
  spent, like after `delete()`), and **animations / hyperlinks / crop / picture
  adjustments** bound to the old picture are **not** carried over. A non-picture
  shape → `ValueError` (pointing at `set_picture_fill`); a missing file →
  `FileNotFoundError` (both before any COM mutation). CLI `shape set-picture --path
  [--alt-text]`; MCP `ppt_edit` op `shape_set_picture` (echoes the new `shapeid` +
  `geometry`).
- **Table columns.** `Table.add_column(values=None, *, before=None)` (over
  `Columns.Add()` to append / `Columns.Add(n)` to insert before column `n`; `values`
  fill top-to-bottom) and `Table.delete_column(index)` (over `Columns(n).Delete()`),
  completing the row/column symmetry — both mirror `add_row` / `delete_row` exactly
  (same `AnchorNotFoundError` kind `"table column"` out-of-range, same `ValueError`
  refusing to delete the last column). CLI `table add-column` / `delete-column`; MCP
  `ppt_edit` ops `table_add_column` / `table_delete_column`.
- **SmartArt per-node text.** `SmartArt.format_node(index, *, bold/italic/underline/
  size/font/color)` formats one node's label — the per-node companion to the coarse
  `recolor_text`. The spike proved **`AllNodes` enumerates in exactly depth-first
  order**, so `read()` now stamps each node with a 1-based `node_index` (its
  depth-first / `AllNodes` position) that `format_node` takes as the address. A
  node's text lives on `TextFrame2`, whose `Font2` differs from the classic `Font`
  (color on `Font.Fill.ForeColor.RGB`, underline the `UnderlineStyle` enum), handled
  by a dedicated `_apply_node_font` helper. CLI `smartart format-node`; MCP
  `ppt_edit` op `smartart_format_node`.

Plus the long-missing CLI version surface (wordlive parity):

- **`pptlive --version`** (`-V`) prints the package version, and `__version__` is
  exported from the package (`importlib.metadata.version`, no manual sync).

### Fixed

The **2026-06-22 fan-out code review** (7 agents, full-source sweep) surfaced 36
findings — no Critical, 5 High, 9 Medium, 22 Low — all resolved on
`fix/code-review-batch-2026-06`. Two were verified already-correct (`save_as("pdf")`
redirect, `shape add --kind chart` default data); the rest are real fixes with
regression tests. The user-visible ones:

- **`find_replace` no longer fuses two paragraphs** (P-01). A right-boundary
  sentinel that ran to `len(s)` could include the trailing paragraph mark in a
  match span, so the overwrite clobbered the `\r` and merged the paragraph into the
  next one. Ported wordlive's sentinel; `find_replace` also now re-verifies the
  located range still normalizes-equal to the captured text before overwriting
  (P-17).
- **A bare `ValueError` / `FileNotFoundError` inside `exec` / `ppt_batch` is now
  reported in place** (P-02 / P-06), not escaped as a whole-batch failure that
  unwinds already-applied ops and defeats `stop_on_error=False`. The two are mapped
  to `invalid_args` centrally in the dispatchers, so the taxonomy is uniform across
  every op handler.
- **`set_paragraphs` on a `Paragraph` anchor now raises** instead of silently
  corrupting the paragraph and dropping per-item formatting (P-03). It is a
  whole-shape verb.
- **`slide_add` placeholder geometry is atomic** (P-04). Every requested KIND is
  resolved (and disambiguated) up front, so a typo'd / ambiguous KIND fails *before*
  the slide is mutated rather than leaving a half-positioned new slide.
- **Busy PowerPoint is no longer misclassified on several read paths.** A transient
  `PowerPointBusyError` (retryable exit 3) used to be swallowed or remapped to
  not-found (exit 2) in `_find_placeholder` (P-05), `deck.active` / `deck.list()`
  (P-09), and the chart axis/data probes (P-28); it now propagates. Relatedly,
  `slide.animations()` no longer fails wholesale when one effect property is
  unreadable — `effect_to_dict` reads are guarded and degrade (P-07).
- **`shapeid` / `reorder` emit the correct `shape:S:N`** (P-08). They keyed on
  `ZOrderPosition`, which isn't guaranteed equal to the `Shapes(idx)` collection
  index (groups, certain placeholder orderings); they now use the true collection
  index, so a `shapeid`-derived `shape:S:N` can't resolve to a different shape.
- **A non-numeric chart value gives a clean, series-named error** (P-10) instead of
  a bare `could not convert string to float`.
- **Theme palette reads route through the `color_hex_or_none` sentinel guard**
  (P-20), so an automatic/inherited palette slot reads back as `null`, not a wrong
  `#000000` — matching every other color read.
- **`snapshot` filenames honor `fmt`** (P-21): `out="deck.png"` with `fmt="jpg"` no
  longer writes JPEG bytes into a `.png` file. And the MCP `deck_snapshot` temp
  directories are now reaped, fixing a slow disk leak in a long-lived server (P-22).
- Plus a batch of robustness / consistency hardening with no behavior change in the
  happy path: TOCTOU double-resolves collapsed (`set_hyperlink` P-12), swallowed
  `LockAspectRatio` failure narrowed (P-23), `bool` rejected as a table axis
  selector (P-27), `retry_on_busy` made `-O`-safe (P-29), duplicate-`Shape.Name`
  caveats documented for name lookup and selection restore (P-24 / P-25), and a
  single shared `exceptions.classify()` / `EXIT_CODE_FOR` now backs both the CLI and
  batch exit-code ladders (P-15).

### Changed

- **`set-paragraphs` prefers `--paragraphs` over `--json`** (P-30). The value-taking
  `--json` option shadowed the global `--json` / `--text` format flag; `--paragraphs`
  is now the documented spelling, with `--json` kept as a back-compat alias.
- **MCP `shape_add` `shape_type` now defaults to `None`** (P-35), matching the
  all-`None` convention of every other shape/geometry param (the handler already
  coalesced to `"rectangle"` for `kind="shape"`, so behavior is unchanged).

### CI

- The test gate now runs on **every PR and push**, not only on a release.

## [0.6.0] — 2026-06-18

### Added

An **authoring-feedback round**, four fixes distilled from a live Claude Desktop
"build a deck while watching PowerPoint" session — each closing a real footgun
that surfaced mid-build:

- **"Follow the work" view policy.** The long-standing "the view jumps back to
  slide 1 after a batch" report was the polite view-restore firing *as designed*
  and then cascading: every atomic batch restored to its pre-batch slide, so slide
  1 became a fixed point. Now `run_batch` (`_batch.py`) detects a batch that
  **adds** a slide (`slide_add` / `slide_duplicate`) and leaves the view on the
  last slide it touched (via `EditScope.allow_view_move()` + an explicit `go_to`)
  instead of snapping back. Pure-edit batches keep the polite restore, and a
  deliberate `navigate` / `show` still wins. Default on; opt out with
  `PPTLIVE_VIEW_FOLLOW=0` (env), MCP `ppt_batch(follow_view=False)`, or CLI
  `exec --no-follow-view`.
- **`geometry` read.** `Slide.geometry_report()` returns the slide size, each
  shape's bounding `box`, an `off_slide` flag, and the `overlaps` pairs (biggest
  first) — so an agent can catch overlapping or off-edge shapes *without* a render.
  Axis-aligned only (rotation is reported, not accounted for). CLI `slide geometry
  N`; MCP `ppt_read` op `geometry`. (Named `geometry`, not `layout`, to avoid
  colliding with `layouts` / `set-layout`.)
- **`shapeid` everywhere.** Every shape read (`shape_to_dict`) *and* every shape
  mutation's return now echoes the restack-proof `shapeid:S:ID` (the new
  `Shape.shapeid`) alongside `anchor_id`, so a chained edit survives the z-order
  drift it causes (the reported `shape_order` footgun — add a shape and every
  later `shape:S:N` shifts).
- **Placeholder geometry on `slide_add`.** An optional `placeholders={KIND:
  {left, top, width, height}}` (points, any subset) repositions the layout's
  placeholders in the *same* op (the "body on the left half beside a right panel"
  case), so there's no add-then-resize fix-up. Validated before any COM call (a
  clean `ValueError` / `invalid_args`); the resulting geometry is echoed back.

The **v1.5-rest animations** work: whole-shape entrance and exit animations,
the sibling of the slide transitions shipped in 0.4.0. De-risked first by the
2026-06-11 spike (`scripts/animation_spike.py`) and a confirmation spike before
hardening (`scripts/animation_curated_spike.py`, net-zero) that verified the full
curated effect set round-trips its `EffectType` and that the `delay` knob
(`Timing.TriggerDelayTime`) round-trips. Shipped across all four front-ends.

- **Shape animations.** `Shape.animate(effect="fade", *, trigger="on_click",
  duration=None, delay=None, exit=False)` appends an effect to the slide's main
  animation sequence (`Slide.TimeLine.MainSequence.AddEffect`). `effect` resolves
  through a curated `MsoAnimEffect` map (`appear`/`fade`/`fly_in`/`float_in`/`wipe`/
  `zoom`/`grow_turn`/`swivel`/`wheel`/`split`) + raw-int passthrough; `trigger` is
  `on_click`/`with_previous`/`after_previous`; `duration`/`delay` are seconds.
  `exit=True` animates the shape **out** (the "disappear" case — the same effect ids
  serve entrance and exit). A shape can carry several effects.
- **Animation reads + clears.** `Slide.animations()` returns the main sequence as
  ordered `{seq_index, shapeid, shape, effect, exit, trigger, duration, delay}` rows
  (each mapped back to its target shape by the drift-proof `shapeid:S:ID`), and is
  folded into `Slide.read()`. `Slide.clear_animations(anchor=None)` wipes the whole
  slide or just one shape's effects; `Shape.clear_animations()` delegates to it.
- **Constants.** Curated `MsoAnimEffect` + `MsoAnimTriggerType` IntEnums with
  `anim_effect_for`/`anim_effect_name`/`ANIM_EFFECT_CHOICES` and
  `anim_trigger_for`/`anim_trigger_name`/`ANIM_TRIGGER_CHOICES` (the
  `entry_effect_for` pattern).
- **Front-ends.** CLI `shape animate`, `shape clear-animations`, `slide animations`,
  `slide clear-animations`; MCP `ppt_edit` ops `shape_animate`/`shape_clear_animations`/
  `slide_clear_animations` (+ params `trigger`/`delay`/`exit`) and `ppt_read` op
  `animations`. Both SKILL guides updated.

A **deck-structure & feedback batch**, four items de-risked together by
`scripts/batch2_spike.py` (net-zero) before hardening:

- **Sections.** `deck.sections` (`SectionCollection`) over
  `Presentation.SectionProperties`: `list()` → `{index, name, first_slide,
  slide_count}` rows, plus `add(name, before_slide=…)` / `rename` / `delete(*,
  delete_slides=False)` / `move`, addressed by 1-based section index. The spike
  pinned the model: `AddBeforeSlide` starts a span at a slide and auto-creates a
  leading "Default Section"; `Delete` keeps slides by default. CLI `section
  list|add|rename|delete|move`; MCP `ppt_read` op `sections` + `ppt_edit`
  `section_add`/`section_rename`/`section_delete`/`section_move`.
- **Headers / footers.** A shared `HeadersFooters` wrapper at two scopes —
  `Slide.headers_footers` (per-slide override) and `Master.headers_footers`
  (deck-wide default) — with `read()` + `set_footer`/`set_slide_number`/`set_date`.
  The spike's footgun is handled: `Footer.Text` / `DateAndTime.UseFormat` are only
  readable while the element is visible, so reads are guarded (null when hidden) and
  setting text auto-shows the element. CLI `slide`/`master` `headers-footers` (read)
  + `set-footer`/`slide-number`/`set-date`; MCP `ppt_read` op `headers_footers`
  (slide-or-master by presence of `slide`) + `ppt_edit` `set_headers_footers`.
- **Direct-vs-inherited font color.** The font read (`anchor` paragraphs) now
  carries `color_source` (`"direct"`/`"theme"`/`"mixed"`) + `theme_color` (the
  inherited slot when themed), the long-open Claude Desktop ask — the spike found
  `ColorFormat.Type` cleanly distinguishes a run color *set on the run* from one
  *cascaded from the theme/master*. New constants `MsoColorType` / `color_source_name`
  / `theme_color_name`.
- **Snapshot size override.** `deck.snapshot(..., width=, height=)` — exact per-slide
  pixels as an alternative to the `max_dim` long-edge cap (one is enough; the other
  follows the aspect ratio; passing both errors). CLI `--width`/`--height`; MCP
  `ppt_render` `deck_snapshot` `width`/`height`. (JPEG quality is **not** controllable
  via COM `Slide.Export` — pixel dimensions are the only render-cost lever, which is
  what a vision model bills on anyway.)

### Notes

Deferred animation long tail (unchanged): per-paragraph effect levels, motion paths,
`EffectParameters`, and reordering effects within a sequence.

## [0.5.0] — 2026-06-12

### Added

The **v1.2 styling-completion** release: advanced fills and shape effects, the
authoring surface that lets an agent make a slide actually look designed. Both
cuts were de-risked first by the 2026-06-11 spikes (`scripts/fill_advanced_spike.py`,
`scripts/effects_spike.py`) and shipped across all four front-ends with dedicated,
explicit verbs (not a string mini-DSL).

- **Gradient fills.** `Shape.set_gradient_fill(colors, *, positions=, style=,
  variant=, degree=, preset=)` — one color (a one-color gradient with a `degree`
  brightness), two colors (a two-color gradient), three+ colors (multi-stop, with
  optional `positions` 0..1 placing the interior stops), or a named `preset`
  (`"ocean"`/`"fire"`/`"rainbow"`/… — 24 presets). `style` picks the sweep
  (`"horizontal"`/`"vertical"`/`"diagonal_up"`/…). Multi-stop rides the legacy
  `GradientStops.Insert` (the spike found `Insert2` won't marshal); stops read back
  sorted by position.
- **Picture fills.** `Shape.set_picture_fill(path)` — fill a shape with an image
  (resolved to an absolute path, the relative-path footgun the spike confirmed; a
  missing file raises `FileNotFoundError`).
- **Pattern fills.** `Shape.set_pattern_fill(pattern, *, fore, back=)` — a two-color
  pattern (`"percent_50"`, `"trellis"`, `"dark_horizontal"`, … or a raw
  `MsoPatternType` int).
- **Shape effects.** `Shape.set_effect(*, shadow=, glow=, soft_edge=, reflection=)` —
  a drop `shadow` (`{color, transparency, blur, size, offset_x, offset_y}`), a `glow`
  (`{color, radius, transparency}`), a `soft_edge` (0-6 preset), and/or a `reflection`
  (0-9 preset); pass `"none"` to turn one off. The spike confirmed all four round-trip
  (no write-only hazard); the read uses `Shadow.Style` (not `.Type`, which goes mixed).
- **Richer fill/effect reads.** Every shape read's `fill` now carries a `type`
  discriminator (`solid`/`gradient`/`patterned`/`picture`/…) plus type-specific detail
  (gradient `stops` + `gradient_style`; pattern `pattern` + `back_color`), and a new
  `effects` field surfaces the shape's active shadow/glow/soft-edge/reflection.
- **Partial-alpha transparency.** `Shape.set_fill(...)` gains `fill_transparency` /
  `line_transparency` (a `0.0..1.0` alpha, 0 opaque, 1 fully transparent) — the
  partial-alpha knob, distinct from `"none"` (which hides the fill/line entirely).
  Every shape read's `fill`/`line` now carries a `transparency` value. Spiked live
  (`scripts/line_alpha_spike.py`).
- **Line dash + arrowheads.** `Shape.set_line_style(*, dash=, begin_arrow=, end_arrow=,
  begin_arrow_size=, end_arrow_size=)` — a `dash` pattern (`"solid"`/`"dash"`/
  `"round_dot"`/`"dash_dot"`/`"long_dash"`/… `MsoLineDashStyle`) and/or arrowheads
  (`"none"`/`"triangle"`/`"open"`/`"stealth"`/`"diamond"`/`"oval"`, with
  `"small"`/`"medium"`/`"large"` sizes). Arrowheads are lines/connectors-only (the
  spike confirmed a closed shape raises). The shape read's `line` now carries `dash`
  (and `begin_arrow`/`end_arrow` when set).
- **CLI.** `shape gradient-fill` / `shape picture-fill` / `shape pattern-fill` /
  `shape effect` / `shape line-style`; `shape fill` gains `--fill-transparency` /
  `--line-transparency`.
- **MCP.** `ppt_edit` ops `shape_gradient_fill` / `shape_picture_fill` /
  `shape_pattern_fill` / `shape_set_effect` / `shape_line_style`; `format` gains
  `fill_transparency` / `line_transparency`. A missing picture path now maps to a clean
  `invalid_args` (not a 500).

### Constants

`MsoFillType` (+ `fill_type_name`), `MsoGradientStyle` (+ `gradient_style_for` /
`gradient_style_name` / `GRADIENT_STYLE_CHOICES`), `MsoPresetGradientType` (+
`preset_gradient_for` / `PRESET_GRADIENT_CHOICES`), `MsoPatternType` (+ `pattern_for` /
`pattern_name` / `PATTERN_CHOICES`), `MsoShadowStyle`, `MsoLineDashStyle` (+
`dash_style_for` / `dash_style_name` / `DASH_STYLE_CHOICES`), `MsoArrowheadStyle` (+
`arrowhead_style_for` / `arrowhead_style_name` / `ARROWHEAD_STYLE_CHOICES`),
`arrowhead_size_for` / `ARROWHEAD_SIZE_CHOICES`.

## [0.4.0] — 2026-06-10

### Added

A **cross-tier quick-wins** release: the cheapest, highest-leverage, independent
cut from three open roadmap tiers — each low-COM-risk, spiked-first on a live deck,
and shipped across all four front-ends (library, CLI, MCP, tests).

- **Shape hyperlinks (the v1.4 navigation cut).** `Shape.set_hyperlink(*, url=None,
  slide=None, screen_tip=None)` makes a shape a clickable link — an external `url`
  (URL / `mailto:` / file path) or an in-deck jump to a 1-based `slide` ("back to
  agenda" navigation); `Shape.remove_hyperlink()` clears it. A shape needs no text
  frame (it's a shape-level `ActionSettings(ppMouseClick)` action), and setting an
  address implicitly flips the action to `ppActionHyperlink`. Every shape read now
  carries a `hyperlink` field (`{address, sub_address}` or `null`). The slide-jump
  `SubAddress` uses the canonical `"<SlideID>,<index>,<title>"` form (spike-verified).
  CLI `shape set-link --url/--slide [--screen-tip]` / `shape remove-link`; MCP
  `ppt_edit` ops `shape_set_hyperlink` / `shape_remove_hyperlink`.
- **Slide transitions (the v1.5 motion cut).** `Slide.set_transition(effect, *,
  duration=None, advance_after=None, advance_on_click=None)` sets a slide's entrance
  transition; `Slide.transition()` reads it back. `effect` is a friendly
  `PpEntryEffect` name (`"fade"`, `"cut"`, `"dissolve"`, `"cover_left"`, … — a curated,
  round-trip-verified subset; raw int passthrough for exotic values) or `"none"`.
  `advance_after=N` sets auto-advance (both `AdvanceOnTime` and the `AdvanceTime`
  seconds, per the spike). Slide reads now include a `transition` sub-dict. CLI
  `slide set-transition --effect/--duration/--advance-after/--on-click`; MCP
  `ppt_edit` op `slide_set_transition`. *Animations remain deferred (the v1.5 long
  tail).*
- **Per-slide background (the v1.2 styling cut).** `Slide.set_background(color)` gives
  a slide its own solid background (the per-slide override of v0.9's deck-wide
  `Master.set_background`); `Slide.follow_master_background()` reverts to inheriting
  the master. Slide reads now include a `background` dict (`{follows_master, type,
  color}`). CLI `slide set-background --color/--follow-master`; MCP `ppt_edit` op
  `slide_set_background`. Solid fills only (gradient/picture deferred).

New constants (added on demand, per convention): `PpMouseActivation`, `PpActionType`,
and `PpEntryEffect` + `entry_effect_for` / `entry_effect_name` / `ENTRY_EFFECT_CHOICES`
(the `chart_type_for` friendly-name pattern). The master-background read helper was
extracted into a shared `background_to_dict` reused by both the master and per-slide
reads. Spikes: `scripts/{hyperlink,transition,slide_background}_spike.py`.

## [0.3.0] — 2026-06-10

### Changed

- **Minimum Python is now 3.11** (was 3.10). The library and the `pptlive[mcp]`
  bundle both require `>=3.11`, and `ruff`/`mypy` target `py311`, so the codebase
  can use `StrEnum` / `assert_never` and other modern typing. Sibling `wordlive`
  is bumping to the same floor in lockstep, so the projects stay in parity. No
  library API change.
- **Internal dispatch refactors (no API or behavior change).** The CLI's
  per-command scaffold (`attach` → pick `--doc` deck → error boundary, repeated
  ~58×) collapsed into a single `_deck_command` decorator. The MCP op surface
  moved from three hand-synced op lists (the `Literal`, the `if op == …` chain,
  the docstring) to a per-tool `StrEnum` + handler registry — one op is now one
  function, and a missing handler is an import-time error. The CLI behavior, MCP
  op vocabulary, and the agent-facing tool schema are all unchanged. **And the whole
  dispatch layer (op enums, registries, every handler, the `_<tool>_core`
  dispatchers, and a new `run_batch`) was extracted into a fastmcp-free
  `pptlive/_batch.py`** that both `mcp/server.py` (now a thin FastMCP wrapper) and
  the CLI `exec` verb import — so the base CLI never pulls in the `[mcp]` extra.
  Invalid op args raise a native `BatchOpError` (the MCP server maps it to
  `ToolError`, the CLI to exit 1); `ppt_batch`'s behavior is unchanged (it now calls
  `run_batch`).
- **A library `ValueError` from a formatting verb now maps to a clean failure** — CLI
  exit 1 and MCP `invalid_args` — instead of a stack trace / 500. This surfaces the
  new v1.6 input guards (e.g. an out-of-range `line_spacing` multiple, or passing
  both the multiple and the points form of a spacing knob) as actionable errors.
- **`write` (`set_text`) now treats `\n` as a real paragraph break** (PPTLIVE-001).
  An LLM building a bullet body with `"a\nb\nc"` previously got **one** paragraph
  full of soft line breaks (`<a:br>`), so the lines were not individually
  addressable as `para:S:N:P`. `\n` / `\r\n` / `\r` are now all normalized to a
  paragraph break, so each line is its own addressable paragraph. A within-paragraph
  soft line break is still available — embed `\v` (`pptlive._anchors.SOFT_BREAK`).
  Docs across the MCP `write` op, the CLI `--text` help, and both SKILL guides were
  corrected (they previously mislabeled `\n` as "paragraphs").
- **The `--doc` deck selector now also matches a deck's full path.** Open decks are
  matched by display `Name` first (the common case); when two decks share a name
  across folders, passing the `FullName` (path) now disambiguates instead of always
  resolving the first match.

### Fixed

- **CLI `shape add --kind shape --text X` now applies the text.** It was silently
  dropped (only the `textbox` branch passed `--text` through), while the MCP
  `shape_add` op already set it — a CLI/MCP drift. Autoshapes created with `--text`
  now carry that text.
- **MCP `ppt_render` `save_as` now honors a `save_format` argument** (default
  `"pptx"`), matching the CLI's `save-as --format`. It previously hard-coded the
  format and always reported `"pptx"`. An unrecognized format surfaces as
  `invalid_args` rather than an unclassified error.
- **Ambiguous fuzzy `replace` now follows the standard CLI failure contract.** It
  used to print a JSON error object on **stdout** *and* exit 5, unlike every other
  failure (which writes only to stderr). The contract is now uniform: stdout JSON
  on success only; the actionable "N matches — set occurrence/all" hint goes to
  stderr with exit 5. The MCP path is unchanged (it still returns the structured
  `matches` for an agent to retry on).
- **Theme/master color reads no longer emit a wrong `#000000` for a theme-linked
  color.** `Master` text-style and background color reads now route through the
  same `color_hex_or_none` theme-sentinel guard that font and shape fill/line reads
  already used, so an inherited/automatic color reads back as `null`, not black.
- **A busy PowerPoint during a defensive read now surfaces as exit 3, not a
  silently degraded field.** `_com.safe_read` (used by every `to_dict`/`read()`
  dump) previously swallowed *all* exceptions, including a genuine
  `PowerPointBusyError` the taxonomy maps to the retryable exit 3 — masking it as a
  missing/default value. It now lets `PowerPointBusyError` propagate while still
  degrading every other per-property failure to its default.
- **`Chart.recolor_text` no longer risks a half-recolored chart on a transient
  busy.** Its core (chart-area + legend/title/data-label sets) now runs under
  `retry_on_busy` like `set_data` — every set is idempotent, so a busy mid-recolor
  retries the whole block instead of leaving a partial. Axes stay best-effort.

### Added

- **Text-model reliability & safe authoring** (v1.6) — hardens the *existing*
  text/format surface against the PowerPoint sharp edges that leak through, adding
  no new object-model coverage. Across library + CLI + MCP + both SKILL guides.
  - **`line_spacing` is disambiguated.** It is a **multiple** (1.0 single, 1.5,
    2.0), so the reviewer's `line_spacing=24` meant 24× line height — text off the
    slide. `format_paragraph` keeps that meaning (multiple → `SpaceWithin` +
    `LineRuleWithin=msoTrue`) and adds **`line_spacing_points`** for an exact point
    height (→ `LineRuleWithin=msoFalse`). The `space_before`/`space_after`
    points-intent is now honest (sets `LineRuleBefore/After=msoFalse`), with
    `space_before_lines`/`space_after_lines` companions for the multiple form.
    Passing both forms of a pair raises `ValueError`; so does a `line_spacing`
    multiple `> 5` unless `force=True` (almost always a points-vs-multiple mix-up).
    CLI gains `--line-spacing-points` / `--space-before-lines` /
    `--space-after-lines` / `--force`; MCP `format` gains the same params.
  - **`set_paragraphs([...])`** — `Anchor.set_paragraphs` takes a list of strings or
    `{text, list_type?, indent_level?, alignment?, line_spacing?, size?, ...}` and
    builds each as its own addressable `para:` (a newline inside an item folds to a
    soft break) — the safe bullet-list path that doesn't rely on newline inference.
    CLI `set-paragraphs --json/--file`; MCP `ppt_edit` op `set_paragraphs`.
  - **Recovery verbs.** `Anchor.reset_format()` resets paragraph *spacing* to clean
    single-spaced defaults — the only unambiguous reset, since PowerPoint exposes no
    "clear formatting" call (re-setting `.Text` does **not** drop run overrides).
    `Shape.reset_to_layout()` restores a placeholder's geometry + default font size
    from its matching `CustomLayout` placeholder (the "5 pt font / shape off the
    slide" repair). CLI `reset-format` / `shape reset-to-layout`; MCP
    `text_reset_format` / `shape_reset_layout`.
  - **Text-frame / autofit diagnostics (read).** `Shape.text_frame_status()` →
    `TextFrameStatus(autosize, word_wrap, margins, overflow_risk)` (autosize read off
    `TextFrame2`; `overflow_risk` is a coarse, mode-derived heuristic — PowerPoint
    exposes no shrink-% on this build). CLI `read text-frame-status`; MCP `ppt_read`
    op `text_frame_status`. New `TextFrameStatus` export + `MsoAutoSize` constant.
  - **Richer paragraph diagnostics.** `paragraph_to_dict` now carries `space_before`
    / `space_after` / `line_spacing` as `{value, mode}` (mode read off the paired
    `LineRule*`) and `run_sizes` (the distinct per-run font sizes — so an agent can
    *see* a stray 5 pt run before it renders). Flows through `ppt_read` op `anchor`.
  - **Non-fatal `warnings` on edits.** `format` edits return a `warnings` array for
    suspicious-but-applied inputs: a forced large line-spacing multiple, a font size
    `< 8` pt, a list applied to a single soft-break paragraph.
  - **Docs.** A "PowerPoint text-model gotchas" section + a formatting-field
    reference table (field → unit → exact COM mapping → per-paragraph-vs-per-run
    scope) + two safe patterns (bullet-list authoring, placeholder repair) in both
    SKILL guides. Grounded by a live, net-zero spike (`scripts/text_model_spike.py`).
- **`exec` — apply a batch script from the CLI as one Ctrl-Z** (v1.0, the last
  specced-but-unbuilt verb). `pptlive exec --script ops.json` runs a
  `{"label", "ops":[...]}` script against one connection and one undo entry. Each op
  defaults to the `edit` tool and uses the live MCP op names; it stops at the first
  failing op (its category maps to the exit code) unless `--continue`, and
  `--no-atomic` fences each op separately. The single-process way to build a slide
  without a command per change. Symbolic `shape:@label` binding stays deferred.
- **Save & PDF export — the explicit file-output verbs** (v1.1, completing the
  output tier). Three never-implicit verbs on `Presentation` (pptlive never
  auto-saves): `deck.save()` persists to the existing file; `deck.save_as(path, *,
  fmt="pptx", overwrite=False)` writes a `.pptx` and **rebinds** the working file to
  it (the open deck becomes that file, matching PowerPoint's Save-As), refusing to
  clobber unless `overwrite=True`; `deck.export_pdf(path)` writes a pixel-faithful
  PDF and is a **read** — it neither rebinds the working file nor clears its dirty
  flag, so your `.pptx` is untouched. A `deck.saved` dirty-flag property joins
  `path` on every `status` deck row (`{name, path, saved, is_active}`), so an agent
  sees unsaved state before deciding to save. `save()` on a never-saved deck raises
  `UnsavedPresentationError` (exit 1) rather than letting PowerPoint silently route
  the file to the user's default cloud folder (a verified `Save()` behavior on
  OneDrive/SharePoint builds). PDF goes through `SaveAs(path, ppSaveAsPDF=32)`:
  `ExportAsFixedFormat` is the nominal API but won't marshal under pptlive's
  late-bound COM dispatch, and `SaveAs`-to-PDF produces the same faithful PDF as a
  pure export. CLI `save` / `save-as PATH [--format pptx] [--overwrite]` /
  `export-pdf PATH`; MCP `ppt_render` ops `save` / `save_as` / `deck_pdf`. New
  `PpSaveAsFileType` constant (`OPEN_XML_PRESENTATION=24`, `PDF=32`).
- **Deck snapshot — whole-deck low-resolution render for vision models** (v1.1).
  `deck.snapshot(out=None, *, slides=None, fmt="png", max_dim=None)` renders slides
  to PNG so a vision model can *see* the whole deck cheaply — the token-cost-aware
  read. The lever is `max_dim`, a **long-edge pixel cap** (only ever lowering
  resolution): a model is billed on an image's pixel *area*, not its DPI, so capping
  the long edge gives a predictable per-slide token budget — and because every slide
  shares one geometry, that budget is *uniform* across the deck (~1000 px stays
  legible for "did my styling land"). The PowerPoint analog of wordlive's snapshot
  but shorter: `Slide.Export` already renders a sized PNG, so there's no PDF/PyMuPDF
  detour and no new dependency. Returns one `Snapshot(slide, image, path)` per slide;
  `slides` is `None` (all) / an `int` (one) / a `(start, end)` inclusive span; with
  `out` it writes files (single → that path, multiple → `<stem>-sN<suffix>`),
  otherwise the bytes ride in `.image`. A read — leaves the viewed slide and Selection
  untouched (no `edit()` fence). CLI `snapshot --slide/--slides/--out/--max-dim
  --format` (path per slide with `--out`, base64 inline otherwise); MCP `ppt_render`
  op `deck_snapshot` (`{slides?, max_dim?, fmt?}`) returns one "slide N" label +
  image block per slide, defaulting `max_dim` to ~1000 px when embedding.
- **Review comments — read + add/reply/delete** (v1.3, the review loop).
  PowerPoint's review-comment channel, across library + CLI + MCP. Comments attach
  to a **slide** at an `(x, y)` point (not a text range) and are **threaded**:
  `slide.comments` is a per-slide `CommentCollection` (1-based; `add`/`list`/`[i]`,
  each comment carrying `author`/`initials`/`text`/`datetime`/`left`/`top` and its
  `replies`), `Comment.reply(text)` appends to the thread, `Comment.delete()` removes
  it, and `deck.comments()` is the deck-wide roll-up. Adding binds to the signed-in
  Office account: `add` sources the modern `Comments.Add2` `ProviderID`/`UserID` off
  any existing comment and falls back to the legacy identity-free `Comments.Add` on a
  comment-less deck (the passed `author`/`initials` are best-effort — `Add2` binds to
  the signed-in account, and on a modern Office build even the legacy `Add` does, so
  they may be ignored). MCP `ppt_read` op `comments`; `ppt_edit` ops `comment_add` /
  `comment_reply` / `comment_delete`. CLI `comment list/add/reply/delete`. No
  resolve/reopen verb — `Comment.Status`/`.Resolved` are not COM-readable on current
  builds (documented).
- **Shape fill & border color** (PPTLIVE-007). `Shape.set_fill(fill=/line=/line_width=)`
  sets a shape's solid fill and/or border (a `#RRGGBB` color, an `(r, g, b)` tuple,
  a raw RGB int, or `"none"` for transparent fill / no border) — the spatial
  complement to `format_text`'s *font* color. `fill=`/`line=`/`line_width=` also ride
  on `add_shape`/`add_textbox`. Exposed as MCP `ppt_edit` op `format`
  (`fill_color`/`line_color`/`line_width`) and `shape_add`, and CLI `shape fill` +
  `shape add --fill/--line/--line-width`. Every shape read now reports `fill` and
  `line` (`{color, visible[, weight]}`), with the same theme-sentinel guard as font
  color (`color_hex_or_none` → `null`, never a wrong `#000000`).
- **Shape z-order control** (PPTLIVE-008). `Shape.reorder("front"|"back"|"forward"|
  "backward")` restacks a shape via `Shape.ZOrder` and returns its new 1-based
  position — so a freshly added background panel can slide *behind* existing content
  (previously every new shape landed on top, forcing a destructive delete-and-rebuild).
  MCP `ppt_edit` op `shape_order` (`order=`); CLI `shape order --to`.
- **`shapeid:S:ID` — a delete-proof shape anchor** (PPTLIVE-010). `slide.shapes.by_id(ID)`
  / `anchor_by_id("shapeid:S:ID")` resolves a shape by its stable `Shape.Id` (the `id`
  already in every shape listing). Unlike `shape:S:N` — a z-order index that shifts
  down when a lower shape is deleted or restacked — a `shapeid` keeps pointing at the
  same shape across structural edits. Resolves live, so it also survives reorder.
- **Composite-text recolor for SmartArt & charts** (PPTLIVE-009). A SmartArt diagram
  / chart has no text anchor, so `format_text` couldn't reach its internal labels —
  on a dark (or any custom-background) theme the inherited black node / axis / legend
  text went invisible with no in-place fix, forcing a rebuild from primitives.
  `SmartArt.recolor_text(color)` recolors every node label; `Chart.recolor_text(color)`
  recolors every **shown** chart text element (legend, both axis tick labels, title,
  per-series data labels) plus the `ChartArea` global default. Coarse "recolor all text
  to X" only, and only what's already displayed (guarded by `HasLegend`/`HasTitle`;
  axes/data-labels best-effort, so a pie chart's absent axes are skipped). MCP `ppt_edit`
  ops `chart_recolor_text` / `smartart_recolor_text`; CLI `chart recolor-text` /
  `smartart recolor-text`. Composite-text *fill* and per-element targeting remain
  deferred — drop to `.com` for those.
- **Placeholder ambiguity guard** (PPTLIVE-004). On Two Content / Comparison
  layouts (two generic `object` content placeholders), `ph:S:body` used to silently
  resolve to the *first* one. It now raises `AmbiguousMatchError` (exit 5 / MCP
  `ambiguous`) listing the candidate `shape:S:N` anchors, consistent with
  `find_replace`'s guard. A more-preferred placeholder type still wins over a
  less-preferred one (so a real `body` beats a generic `object`); only an *equal*
  best-rank tie is ambiguous.
- **Richer effective font in `ppt_read` op `anchor`** (PPTLIVE-003). Each paragraph
  now carries a `font` block — `bold`/`italic`/`underline` as `true`/`false`/
  `"mixed"` (the `msoTriStateMixed` signal `is_true` used to discard), `size`,
  `font` name, and `color` (`#RRGGBB`, or `null` for an inherited theme/automatic
  color). These are *effective* (rendered) values; COM exposes no general per-run
  "directly set vs inherited" flag (only color distinguishes a literal RGB from a
  theme color) — documented honestly, validated by `scripts/inherit_probe.py`.
- **`PPTLIVE_VIEW_DEBUG` env var** traces what `snapshot`/`restore` capture (with
  the thread name) to stderr — a zero-overhead diagnostic for "view jumps to slide
  1" reports in MCP hosts we can't attach a debugger to.

### Fixed

- **A deliberate `navigate` / `show` inside an atomic `ppt_batch` is no longer
  snapped back** to the pre-batch slide on scope exit (the batch's single
  `EditScope` now opts out of the view restore once a view-moving command runs).
  Standalone `ppt_render navigate` was already correct (no enclosing scope).
- **`find` `context` snippet** now renders paragraph/line separators as visible
  glyphs (`⏎` / `↵`) instead of flattening them to spaces (PPTLIVE-006); offsets
  are unaffected.

### Changed (ergonomics)

- **`master_format_text_style` / `master_format_paragraph_style` `level` now
  defaults to `1`** (library, CLI, and MCP) — the natural choice for `title`, which
  has a single level. Previously omitting it was an error.
- **Ambiguity error wording is surface-neutral** (PPTLIVE-005): it names both the
  MCP params (`occurrence=N` / `replace_all=true`) and the CLI flags
  (`--occurrence` / `--all`), instead of only the CLI flags.
- **Every MCP tool description now contains "PowerPoint"** plus its action verbs
  (PPTLIVE-002), so a `tool_search("powerpoint")` surfaces all five tools (it used
  to find only `ppt_edit` / `ppt_batch`).

### Docs

- Documented the generic `object` content placeholder kind and the `body`→`object`
  alias (CLAUDE.md anchor table + both SKILL guides), and the chart series ordering
  rule (insertion order; bar charts render bottom-to-top by Excel convention — not
  a reorder).
- Documented shape fill/border, z-order, and the `shapeid:S:ID` handle across the
  docs site (`concepts.md`, `cli.md`), both SKILL guides, and CLAUDE.md. Noted the
  one styling gap **not** yet closed: SmartArt-node and chart-internal **text color**
  remain unaddressable (PPTLIVE-009) — recolor needs rebuilding those composites from
  primitives for now.

> **Note on the recurring "view jumps to slide 1" report:** the fix that landed in
> 0.1.3 (COM apartment held open) is intact, and the current source preserves the
> view under every tested path (in-process and the real `pptlive-mcp` stdio server
> — see `scripts/view_repro.py` / `scripts/view_stdio_repro.py`). If a Claude
> Desktop install still snaps to slide 1 on every action, it is running a **stale
> bundle environment** predating 0.1.3 — `uv cache clean pptlive` and reinstall the
> extension (a version bump forces a fresh resolve).

## [0.2.0] — 2026-06-08

### Added

- **Fuzzy find / replace across the deck — the last wordlive surface-parity gap.**
  `find` and `find_replace` are now live on the library (`Presentation.find` /
  `find_replace`), the CLI (`find`, `replace --find`), and MCP (`ppt_read` op
  `find`, `ppt_edit` op `find_replace`; both also work inside `ppt_batch`).
  PowerPoint has no deck-wide character stream, so search is a **traversal** of
  every text frame — shapes, table cells, and speaker notes — and each hit is
  reported against a resolvable text anchor (`shape:S:N`, `cell:S:N:R:C`,
  `notes:S`) with a 0-based in-frame offset, plus a context snippet. `scope` (CLI
  `--in`) restricts the search to a `slide:S` or any text anchor.
  - Matching reuses wordlive's fuzzy core (NFKC + smart-quote / dash / NBSP folds
    + whitespace collapse), so text an LLM re-typed off a slide still matches the
    original glyphs; it is case-sensitive, like wordlive.
  - Replacement writes through `TextRange.Characters`, so only the matched span
    changes and the rest of the frame keeps its run formatting. Matches are
    computed once up front (not via a re-scanning native `.Replace` loop), which
    sidesteps both the first-only and the offset-drift hazards a replacement that
    re-contains the search text would otherwise trigger.
  - One match auto-applies; several without `--all` / `--occurrence` raise
    `AmbiguousMatchError` (exit 5, listing the matches); zero matches raise
    `AnchorNotFoundError` (exit 2). `find` itself never raises on zero — it
    returns an empty list. The pre-existing `replace --anchor-id` whole-anchor
    form is unchanged.
  - Grounded by a live, net-zero COM spike (`scripts/findreplace_spike.py`).

## [0.1.3] — 2026-06-04

### Fixed

- **MCP server no longer jumps the user's view to the title slide (and no longer
  crashes).** `com_apartment()` previously did a balanced
  `CoInitialize`/`CoUninitialize` on every `attach()`. That is harmless for
  one-shot CLI processes, but the long-lived MCP server re-`attach()`es on every
  tool call, firing `CoUninitialize` repeatedly on its event-loop thread. That
  destabilises pythoncom: it drops PowerPoint's automation connection — snapping
  the active window back to slide 1 — and, under repetition, corrupts COM proxy
  state into a hard segfault (reproduced within ~6 `attach()` cycles). COM is now
  initialised once per thread and never uninitialised (the OS reclaims it at
  thread/process exit), so the server holds one stable apartment across all its
  tool calls. Verified end-to-end: 12 real MCP tool calls keep the view fixed and
  no longer crash.

### Docs

- README: added a hands-on review of pptlive driven from Claude Desktop.

## [0.1.2] — 2026-05-29

### Added

- **`ppt_render` returns rendered images inline so remote MCP hosts can see
  them.** Image-producing ops (`slide_image` / `shape_image`, and the same
  commands inside `ppt_batch`) now return the pixels *through* the MCP call as a
  base64 `ImageContent` block, not just a filesystem path — so a hosted client
  (e.g. claude.ai talking to a local bundle) whose model runs in a separate
  sandbox can still complete the render → look → iterate loop. Both the inline
  image *and* the structured `path`/metadata are returned, so a co-located
  filesystem tool still has the path. The image is encoded exactly once (the
  structured content carries only the small path dict), verified to survive
  FastMCP's inferred output-schema validation. `slide_image` defaults to ~1024 px
  on the long edge to keep text-heavy slides cheap (override with `width`/`height`,
  or `embed=False` for path-only).

### CI

- Bumped the release workflow's GitHub Actions to their Node 24 majors.

## [0.1.1] — 2026-05-29

### Added

- Added an MIT `LICENSE` file and declared the license in the package metadata.

## [0.1.0] — 2026-05-29

Initial public release. `pptlive` drives a **running** Microsoft PowerPoint
instance from Python over COM (pywin32) — *xlwings, but for PowerPoint*, and
built for LLM agents. It is the PowerPoint sibling of
[`wordlive`](https://github.com/thomas-villani/wordlive), copying its structure,
error taxonomy, `EditScope` shape, CLI contract, `_com` seam, and test approach.

### Added

- **Live editing over COM**, with a politeness model that preserves the user's
  viewed slide, shape/text selection, and focus by default; only verbs that must
  move the view (`go_to`, `show.goto`, `allow_view_move()`) say so in their name.
- **Atomic undo** — `deck.edit(...)` fences a block with `StartNewUndoEntry()` so
  the whole block is one Ctrl-Z.
- **Slide lifecycle** — add / delete / duplicate / move / set-layout, with layout
  resolution.
- **Shapes & geometry** — add textbox / autoshape / picture; move / resize / delete.
- **Text structure** — paragraph anchors, insert, paragraph/font formatting, bullets.
- **Hierarchical anchors** — `slide:S`, `shape:S:N`, `ph:S:KIND`, `para:S:N:P`,
  `cell:S:N:R:C`, `notes:S` (slide-index-first, resolved live).
- **Render & live selection** — slide/shape export to PNG, selection read, and the
  `here:` anchor.
- **Tables** — `add_table`, `cell:S:N:R:C` anchors, table read / add-row / delete-row.
- **Live slide show control** — `deck.show`.
- **Pictures** — alt text and per-shape image export.
- **Charts** — `add_chart` and the `Chart` wrapper (data via embedded Excel).
- **SmartArt** — generate diagrams and read nodes back to reconstruct the tree.
- **Theme & master styling** — deck-wide palette, fonts, text styles, background.
- **CLI** — one JSON object per invocation on stdout, deterministic exit codes,
  plus `llm-help`, `install-skill`, and `install-mcp`.
- **MCP server** (`pptlive[mcp]`) — five op-dispatch tools
  (`ppt_read` / `ppt_edit` / `ppt_render` / `ppt_show` / `ppt_batch`) and
  `pptlive://guide` resources, for Claude Desktop and other MCP clients.
- **Agent skills** — two bundled guides (`pptlive-cli` + `pptlive-python`).
- **One-click `.mcpb` bundle** for installing the MCP server.
- **Docs site** — MkDocs Material, published to GitHub Pages on push to `main`.
- **Release automation** — `bump-my-version` syncs the root and MCPB bundle
  versions; a `v*` tag publishes to PyPI via trusted publishing.

[Unreleased]: https://github.com/thomas-villani/pptlive/compare/v0.9.1...HEAD
[0.9.1]: https://github.com/thomas-villani/pptlive/compare/v0.9.0...v0.9.1
[0.9.0]: https://github.com/thomas-villani/pptlive/compare/v0.8.0...v0.9.0
[0.8.0]: https://github.com/thomas-villani/pptlive/compare/v0.7.0...v0.8.0
[0.7.0]: https://github.com/thomas-villani/pptlive/compare/v0.6.0...v0.7.0
[0.6.0]: https://github.com/thomas-villani/pptlive/compare/v0.5.0...v0.6.0
[0.5.0]: https://github.com/thomas-villani/pptlive/compare/v0.3.0...v0.5.0
[0.3.0]: https://github.com/thomas-villani/pptlive/compare/v0.2.0...v0.3.0
[0.2.0]: https://github.com/thomas-villani/pptlive/compare/v0.1.3...v0.2.0
[0.1.3]: https://github.com/thomas-villani/pptlive/compare/v0.1.2...v0.1.3
[0.1.2]: https://github.com/thomas-villani/pptlive/compare/v0.1.1...v0.1.2
[0.1.1]: https://github.com/thomas-villani/pptlive/compare/v0.1.0...v0.1.1
[0.1.0]: https://github.com/thomas-villani/pptlive/releases/tag/v0.1.0
