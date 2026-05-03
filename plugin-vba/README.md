# plugin-vba

The CorelDRAW macro project for DesignPrompt v1.

## Files

| File | Purpose | Status |
|---|---|---|
| `DesignPrompt.bas` | Entry-point macros — what users run from `Tools → Macros → Run Macro`. | Sprint 2 |
| `LayoutRenderer.bas` | Walks a layout dict (matching `schemas/layout.schema.json`) and creates Corel shapes/text. | Sprint 2 |
| `LLMClient.bas` | Provider adapters (OpenAI-compatible / Anthropic / Gemini). | Sprint 3 (todo) |
| `Config.bas` | Settings persistence to `%APPDATA%\DesignPrompt\config.json`. | Sprint 4 (todo) |
| `third_party/JsonConverter.bas` | VBA-JSON, dropped in by the user. See [`third_party/README.md`](third_party/README.md). | required for Sprint 3+ |

## Install for development

There are two ways to load the macros into CorelDRAW.

### Option A — paste into Macro Editor (fastest for iteration)

1. Open CorelDRAW.
2. `Alt+Shift+F11` opens the VBA editor.
3. In the Project Explorer (left pane), right-click `GlobalMacros (GlobalMacros.gms)` → `Insert → Module`.
4. Open one of the `.bas` files in this folder, copy everything **after** the `Attribute VB_Name = "..."` line, and paste into the new module.
5. Rename the module to match the `Attribute VB_Name` value (e.g. `DesignPrompt`).
6. Repeat for each `.bas` file.

### Option B — import the `.bas` files directly

1. `Alt+Shift+F11` for the VBA editor.
2. Right-click `GlobalMacros` → `Import File...` → pick a `.bas` file.
3. Repeat for each file.

Either way, the macros then show up under `Tools → Macros → Run Macro` in CorelDRAW.

## Run the demos

| Macro | What it does |
|---|---|
| `DesignPrompt.DrawTestBusinessCard` | Sprint 1: hard-coded card via direct CorelDRAW API calls. Quick smoke test. |
| `DesignPrompt.DrawCardFromLayout` | Sprint 2: same card, but built from a layout dict and rendered through `LayoutRenderer`. Proves the JSON pipeline. |

If `DrawCardFromLayout` produces the same card as `DrawTestBusinessCard`, the renderer is correct and we're ready to wire in real LLM-generated layouts.

## Coordinate convention (important)

The schema uses **top-left origin, Y-down**. CorelDRAW uses bottom-left origin, Y-up. `LayoutRenderer` does the flip. **Do not** propagate Corel's convention into the schema, the LLM prompts, or the example layouts — keep top-left everywhere outside the renderer.

## CorelDRAW 2018 / repack notes

This project targets CorelDRAW 2018 specifically. Newer versions add APIs (e.g. `Document.Bleed`) we deliberately avoid for compatibility. If you're on a repack install, VBA generally works but VSTA may be partially broken — stick to the VBA path.
