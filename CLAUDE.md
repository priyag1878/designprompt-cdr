# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## What this is

**DesignPrompt for CorelDRAW** — open-source (MIT) CorelDRAW add-on. Prompt → editable vector layout. **BYO LLM**: user supplies their own provider (OpenAI, OpenRouter, Ollama, Anthropic, Gemini, anything OpenAI-compatible). No backend service.

`plan.md` is the source of truth for scope, architecture, and roadmap. Read it first.

## Repository layout

```
plugin-vba/             # The CorelDRAW macro project (v1 implementation)
  DesignPrompt.bas        # Entry-point macros
  LayoutRenderer.bas      # JSON/dict → CorelDRAW shapes
  LLMClient.bas           # (Sprint 3+) provider adapters
  Config.bas              # (Sprint 4+) settings persistence
  third_party/
    JsonConverter.bas     # VBA-JSON, drop-in (not committed; see third_party/README.md)
schemas/
  layout.schema.json      # The contract between LLM and renderer
examples/
  layouts/                # Hand-written layout JSON files for tests/demos
docs/                     # User-facing install + provider setup
plan.md
README.md
LICENSE                   # MIT
```

## Architecture in one paragraph

VBA macro inside CorelDRAW. UI panel collects prompt + structured fields. `LLMClient` calls the user's configured provider over `WinHttp.WinHttpRequest.5.1`. Response goes through `JsonConverter.ParseJson` (VBA-JSON), then into `LayoutRenderer.RenderLayout` which walks the dict and creates Corel shapes/text via `ActiveLayer.CreateRectangle` and `ActiveLayer.CreateArtisticText`. The whole point is that everything stays editable — no flattening, no bitmaps in the MVP path.

## Critical interfaces

### Layout schema (`schemas/layout.schema.json`)

The most important contract in the system. The LLM is asked to produce JSON matching this schema; the renderer consumes it. Both ends must agree.

- **Coordinate origin: top-left of page, Y increases down.** CorelDRAW's native origin is bottom-left, Y up — `LayoutRenderer` flips internally. Don't propagate Corel's convention into the schema or the LLM prompts.
- Units: mm everywhere except `size_pt` (font size).
- Colors: CMYK arrays `[c, m, y, k]`, 0–100 each. CMYK from the start, never RGB or hex in v1 — this is a print product.

### Provider adapter shape (Sprint 3+)

Every adapter exposes `LLMClient.Generate(prompt As String, schema As String) As Object` that returns a parsed layout dict. The OpenAI-compatible adapter alone covers ~90% of providers; only Anthropic and Gemini need their own. Reasoning models (DeepSeek R1, Claude thinking, GPT o-series) are handled by extracting the first balanced `{...}` block from the response — no per-model branching.

## Constraints to respect

- **Editability is the product.** Never flatten to bitmap in the MVP path. Anything that produces a flattened layer defeats the differentiation in `plan.md` §2.
- **CMYK only for v1.** Print shop is the primary user.
- **No mandatory backend.** The plugin must work offline against Ollama as well as it works against OpenAI. If a feature requires a server we run, it doesn't ship in v1.
- **Settings live in `%APPDATA%\DesignPrompt\config.json`**, not the registry. Inspectable + portable + easy for OSS users to share/template.
- **VBA-JSON is a hard dependency for HTTP/LLM features but not committed to the repo** — see `plugin-vba/third_party/README.md` for why and how. Don't hand-roll a JSON parser.

## CorelDRAW VBA gotchas (learned the hard way on this install)

- Drawing methods live on `Layer`, not `Shapes` collection. Use `ActiveLayer.CreateRectangle(LeftX, TopY, RightX, BottomY)` and `ActiveLayer.CreateArtisticText(x, y, text)`. `Shapes.AddRectangle` does not exist.
- `CreateRectangle` takes (LeftX, **TopY**, RightX, **BottomY**) — Y axis is up in Corel, so TopY > BottomY. The renderer's flip math depends on this.
- Text formatting goes through `Shape.Text.Story.Font` / `.Size`. Don't set `.Bold = True` directly — `Bold` is a tristate (`cdrTrue`/`cdrFalse`/`cdrMixed`), not a Boolean.
- This codebase targets **CorelDRAW 2018** specifically (the install is a repack — see `docs/` for caveats). Newer versions add APIs (e.g. `Document.Bleed`) we deliberately avoid for compatibility.
- Late-bind `CreateObject("Scripting.Dictionary")` rather than requiring users to add the Microsoft Scripting Runtime reference. Same for any other COM dependency.

## Sprint state

- ✅ **Sprint 1**: VBA drawing pipeline proved on target install (editable card from code).
- 🔨 **Sprint 2** (current): JSON-driven renderer. Hard-coded layout dict → same card.
- ⏳ Sprint 3+: LLM integration, settings, panel UI, multi-provider, public release.

## When in doubt

- Adding a new layout primitive (ellipse, line, group)? Update `schemas/layout.schema.json` first, then `LayoutRenderer`, then a test layout in `examples/`.
- Adding a new provider? Reuse the OpenAI-compatible adapter if at all possible — most "new" providers are OpenAI-compatible. Only fork the adapter if the request/response shape genuinely differs.
- Adding a feature that requires a backend? Stop. It doesn't belong in v1. Move it to "Phase 3: optional self-hosted relay" in `plan.md`.
