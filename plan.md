# DesignPrompt for CorelDRAW — Plan (v2)

**Project:** DesignPrompt for CorelDRAW
**Author:** Printigly
**License:** MIT (open source)
**Started:** May 2026

---

## 1. Concept

DesignPrompt is an open-source CorelDRAW add-on. The user types a natural-language prompt (e.g. *"Minimalist black and gold business card for a luxury wedding planner"*), the plugin asks an LLM for a structured layout, and draws the result as **fully editable vector objects** directly inside CorelDRAW.

Key properties:
- **BYO LLM** — works with OpenAI, OpenRouter, Ollama (local), Anthropic, Google, or any OpenAI-compatible endpoint. The user supplies their own provider, model, and API key.
- **No backend required.** The plugin talks to the LLM directly. Nothing routes through a server we run.
- **Open source** under MIT. Community can add providers, layout types, templates.
- **Print-ready by default.** Page size, bleed, and CMYK are set automatically per design type.

---

## 2. Differentiation vs. existing tools

| Capability | Corel Vision FX / AI Generate | Vector FX | DesignPrompt |
|---|---|---|---|
| Prompt-based generation | yes | yes | yes |
| Output | raster / effects | individual SVGs | full multi-element page layout |
| Editable Corel objects | limited | per-graphic | yes (shapes + text + colors) |
| Print setup (size/bleed/CMYK) | manual | manual | automatic per design type |
| Choice of LLM provider | locked | locked | any (BYO key) |
| Self-hostable / offline | no | no | yes (via Ollama or LM Studio) |

The product gap DesignPrompt fills: **prompt → complete print-ready editable layout**, with the user in control of which model runs.

---

## 3. Target users

- **Print shops** (Printigly and similar): walk-in/online business cards, flyers, T-shirts. Wants speed.
- **Freelance designers** on CorelDRAW: wants AI starting points without losing editability.
- **Small businesses / marketing staff**: needs a quick professional design without a designer.

MVP focuses on **business cards**. Flyers and T-shirts come after the pipeline is solid.

---

## 4. Architecture

Two layers, no backend:

```
┌──────────────────────────────────────────┐
│  CorelDRAW Plugin (VBA macro for v1)     │
│  ┌─────────────────────────────────────┐ │
│  │  UI panel: prompt + fields          │ │
│  ├─────────────────────────────────────┤ │
│  │  LLMClient: provider adapters       │ │
│  │   ├─ OpenAI-compatible              │ │
│  │   ├─ Anthropic                      │ │
│  │   └─ Google Gemini                  │ │
│  ├─────────────────────────────────────┤ │
│  │  LayoutRenderer: JSON → Corel API   │ │
│  ├─────────────────────────────────────┤ │
│  │  Config: profiles in %APPDATA%      │ │
│  └─────────────────────────────────────┘ │
└──────────────┬───────────────────────────┘
               │ HTTPS
               ▼
       User's chosen LLM endpoint
       (OpenAI / OpenRouter / Ollama / etc.)
```

### 4.1 Provider abstraction

One adapter per protocol family:

- **OpenAI-compatible** — single adapter covers OpenAI, OpenRouter, Ollama, LM Studio, Together, Groq, DeepInfra, vLLM, llama.cpp server, and most local runtimes. ~90% of cases.
- **Anthropic** — separate adapter for `messages` API shape.
- **Google Gemini** — separate adapter for `generateContent` shape.

Anything weirder routes through OpenRouter, which exposes most models behind the OpenAI-compatible adapter.

### 4.2 Reasoning / thinking models

Models like DeepSeek R1, Claude with extended thinking, and GPT o-series can emit reasoning content alongside the answer. The plugin ignores all of it: after the response comes back, we extract the first balanced `{...}` block and parse that. This works for every provider without per-model branching.

### 4.3 Data flow

1. User opens DesignPrompt panel in CorelDRAW.
2. User picks design type (business card), fills required fields, types prompt.
3. Plugin builds a prompt that includes the JSON schema and asks for a layout.
4. Plugin calls the user's configured LLM endpoint.
5. Plugin parses the layout JSON, validates against schema, renders via the CorelDRAW object model.
6. User edits anything they want — text, colors, positions — directly on the canvas.

---

## 5. CorelDRAW integration

### 5.1 Implementation language

**v1: VBA macro** (`.gms` file). Reasons:
- Built into CorelDRAW, no Visual Studio install, no .NET project setup.
- Lowest-friction install for end users — drop one file in the GMS folder.
- Already validated on Sprint 1: VBA on the target install can create documents, draw shapes, place editable text, and apply CMYK fills.

**v2: VSTA C# add-on** (post-MVP). Better UI, NuGet packages, real HTTP/JSON libraries, dockable panel. Port once the VBA prototype is feature-complete.

### 5.2 CorelDRAW APIs used

- `CreateDocument`, `Document.Unit`, `Page.SetSize` — page setup.
- `ActiveLayer.CreateRectangle(LeftX, TopY, RightX, BottomY)` — shapes.
- `ActiveLayer.CreateArtisticText(x, y, text)` — text. `Text.Story.Font` / `.Size`.
- `Shape.Fill.UniformColor.CMYKAssign(c, m, y, k)` — print-correct colors.
- `Shape.Outline.SetNoOutline` / `.Color.CMYKAssign` / `.Width` — outlines.
- `ActiveWindow.ActiveView.ToFitPage` — fit view after render.

Note: CorelDRAW's native coordinate origin is bottom-left, Y up. The plugin's schema uses top-left origin to match designer intuition; the renderer flips internally.

### 5.3 VBA-specific dependencies

- **HTTP**: `WinHttp.WinHttpRequest.5.1` (built into Windows; supports timeouts, no IE proxy weirdness).
- **JSON**: [VBA-JSON](https://github.com/VBA-tools/VBA-JSON) (Tim Hall, MIT). Single `.bas` file dropped into the project. Hand-rolling a JSON parser in VBA is a trap.
- **Dictionaries / arrays**: late-bound `Scripting.Dictionary` and `Collection`. No reference setup required.
- **Settings**: JSON file in `%APPDATA%\DesignPrompt\config.json`. Inspectable, portable, OSS-friendly.

VBA is single-threaded, so an LLM call blocks the CorelDRAW UI for a few seconds. Acceptable for v1. WinHttp's async mode is a v2 polish.

---

## 6. Layout JSON contract

The schema (see `schemas/layout.schema.json`) is the most important interface in the system. It is what the LLM is asked to produce, and what the renderer consumes. Everything else is plumbing.

### 6.1 Conventions

- **Origin**: top-left of page. `x_mm` increases right, `y_mm` increases down.
- **Units**: millimeters everywhere except font size, which is points (`size_pt`).
- **Colors**: CMYK arrays `[c, m, y, k]` with each channel 0–100. Print-correct from the start.
- **Versioning**: every layout has a `version` field. v1 is the only version today.

### 6.2 Example (business card)

```json
{
  "version": 1,
  "page": { "width_mm": 88.9, "height_mm": 50.8, "bleed_mm": 3 },
  "palette": {
    "background": [90, 70, 0, 60],
    "accent":     [0, 35, 90, 0],
    "text":       [0, 0, 0, 0]
  },
  "elements": [
    { "type": "rectangle", "x_mm": 0,  "y_mm": 0,  "width_mm": 88.9, "height_mm": 50.8, "fill_cmyk": [90, 70, 0, 60] },
    { "type": "rectangle", "x_mm": 0,  "y_mm": 0,  "width_mm": 6,    "height_mm": 50.8, "fill_cmyk": [0, 35, 90, 0] },
    { "type": "text",      "x_mm": 12, "y_mm": 19, "content": "Arjun Sharma",     "font": "Arial", "size_pt": 18, "fill_cmyk": [0, 0, 0, 0] },
    { "type": "text",      "x_mm": 12, "y_mm": 25, "content": "Founder",           "font": "Arial", "size_pt": 9,  "fill_cmyk": [0, 35, 90, 0] }
  ]
}
```

### 6.3 Why a `palette` block

Not used by the renderer for v1. It's there so the future Recolor panel can do theme swaps: replace the logical `accent` color across every element that referenced it, instead of doing find-and-replace on raw CMYK values.

---

## 7. Color grading (Phase 2)

Once the prompt → layout → render pipeline is solid, add a Recolor panel:

- **Theme presets**: Dark, Pastel, Neon, Corporate, Elegant, Fresh. Each maps `palette.primary` / `accent` / `text` / `background` to a different CMYK set, then re-renders or in-place edits matching shapes.
- **Custom palette**: user picks primary/accent; plugin maps them onto the logical palette.
- **Find & replace colors**: programmatic version of CorelDRAW's built-in feature. Walks `ActivePage.Shapes`, replaces fills matching color A with color B.
- **Copy style**: fill/outline copy from a master shape onto all selected.

---

## 8. Roadmap

### MVP (open source v0.1)
- [x] Sprint 1: VBA drawing pipeline. Hard-coded card draws editable shapes. ✅ Done.
- [ ] Sprint 2: JSON-driven renderer. Same card, but built from a layout dict / JSON.
- [ ] Sprint 3: LLM integration. OpenAI-compatible adapter first. WinHttp + VBA-JSON.
- [ ] Sprint 4: Settings panel. Provider profiles, model picker, key storage.
- [ ] Sprint 5: Prompt/fields panel. End-to-end: type prompt → see editable card.
- [ ] Sprint 6: Anthropic + Gemini adapters. Reasoning-content stripping verified across providers.
- [ ] Sprint 7: Public release. README, install guide, example prompts, GitHub Actions for `.gms` packaging.

### v0.2
- Flyer and T-shirt design types.
- Recolor panel (theme presets, palette swap, find/replace colors).
- Multiple variations per prompt (3 options).

### v0.3+
- VSTA C# port for richer dockable UI.
- AI image backgrounds (Stable Diffusion / DALL·E) as optional bitmap layer.
- CSV batch (one card per row).
- Brand profiles for recurring clients.
- Optional self-hosted relay backend (for orgs that want shared keys + audit logs).

---

## 9. Difficulty assessment

Reduced from the v1 plan because the backend is gone.

| Component | Difficulty | Notes |
|---|---|---|
| CorelDRAW drawing (VBA) | 4/10 | Already proved on the target install. |
| JSON-driven renderer | 3/10 | Mechanical translation from schema to API calls. |
| HTTP + JSON in VBA | 4/10 | WinHttp + VBA-JSON are well-trodden paths. |
| Provider adapters | 4/10 | Three formats, all documented. Reasoning extraction is one regex. |
| Settings UI / persistence | 5/10 | VBA UserForms are dated but workable. |
| Color grading | 5/10 | Object traversal once layout works. |
| Distribution (`.gms`) | 3/10 | Single-file install. |
| VSTA port (post-MVP) | 7/10 | Same pain points the v1 plan flagged. |

**Overall MVP**: ~5/10. The hardest remaining piece is making VBA UserForms not look like 1998.

---

## 10. Open source plan

- **Repo**: `designprompt-cdr` (placeholder; rename if needed).
- **License**: MIT.
- **Layout**:
  ```
  ├── plugin-vba/           # The macro project
  │   ├── DesignPrompt.bas
  │   ├── LayoutRenderer.bas
  │   ├── LLMClient.bas       (Sprint 3+)
  │   ├── Config.bas          (Sprint 4+)
  │   └── third_party/
  │       └── JsonConverter.bas  (VBA-JSON, drop-in)
  ├── schemas/
  │   └── layout.schema.json
  ├── examples/
  │   └── layouts/
  ├── docs/
  │   └── (install, provider setup, contributing)
  ├── plan.md
  ├── README.md
  ├── LICENSE
  └── CLAUDE.md
  ```
- **Releases**: tagged `.gms` file as a GitHub release artifact. Users download one file.
- **Provider setup docs**: one short page per provider (OpenAI, OpenRouter, Ollama, Anthropic, Gemini) with the exact base URL + example model ID.

---

## 11. Immediate next steps

1. ~~Validate CorelDRAW environment + draw a test card via VBA.~~ ✅ Done.
2. Write `LayoutRenderer.bas` that consumes a layout dict and produces the same card. (Sprint 2 starts here.)
3. Define the schema in `schemas/layout.schema.json` and an example in `examples/layouts/`.
4. Add `LLMClient.bas` with the OpenAI-compatible adapter and a hard-coded test endpoint.
5. Wire the panel: prompt input → LLM call → parse → render.
6. Tag v0.1, publish to GitHub.
