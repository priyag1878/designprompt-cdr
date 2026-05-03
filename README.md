# DesignPrompt for CorelDRAW

> Prompt-driven, fully editable vector layouts inside CorelDRAW. Bring your own LLM.

DesignPrompt turns a natural-language prompt into a print-ready, **editable** business card / flyer / T-shirt layout — directly inside CorelDRAW. Page size, bleed, and CMYK colors are set automatically. Every shape and text object stays editable: nothing is flattened to a bitmap.

You connect your own LLM provider — **OpenAI, OpenRouter, Ollama (local), Anthropic, Google Gemini**, or anything OpenAI-compatible. Nothing leaves your machine except the request you send to the model you chose.

**Status:** pre-alpha. The CorelDRAW drawing pipeline works (Sprint 1 ✅). LLM integration is in progress.

## Why

CorelDRAW already ships AI tools (Vision FX, Vector FX), but they generate raster images or single graphics — not full editable print layouts. Existing third-party plugins automate production tasks, not creative layout. DesignPrompt fills that gap, and does it open-source so any print shop, freelancer, or agency can run it on whatever model they trust.

## How it works

```
prompt + fields ──► your LLM ──► layout JSON ──► CorelDRAW shapes/text
```

1. Open the DesignPrompt panel in CorelDRAW.
2. Pick a design type (business card), fill in a few fields, type a prompt.
3. Plugin asks your configured LLM for a layout matching the schema.
4. Plugin renders the layout as editable vector objects on a print-ready page.
5. Edit anything you want — text, colors, layout — directly on the canvas.

## Install

**v1 ships as a VBA macro.** No installer, no Visual Studio, just one file.

1. Download the latest `.gms` from the [Releases](#) page (coming soon).
2. Drop it into `Documents\Corel\Corel Content\GMS\` (or import via CorelDRAW's Macro Manager).
3. In CorelDRAW: `Tools → Macros → Run Macro` → `DesignPrompt.DrawTestBusinessCard` to verify.

For the LLM features, you also need [VBA-JSON](https://github.com/VBA-tools/VBA-JSON) — see [`plugin-vba/third_party/README.md`](plugin-vba/third_party/README.md).

## Provider setup

Each provider needs a base URL, model ID, and (usually) an API key. See [`docs/providers.md`](docs/providers.md) for one-page setup per provider.

| Provider | Base URL | Adapter |
|---|---|---|
| OpenAI | `https://api.openai.com/v1` | OpenAI-compatible |
| OpenRouter | `https://openrouter.ai/api/v1` | OpenAI-compatible |
| Ollama (local) | `http://localhost:11434/v1` | OpenAI-compatible |
| LM Studio (local) | `http://localhost:1234/v1` | OpenAI-compatible |
| Anthropic | `https://api.anthropic.com/v1` | Anthropic |
| Google Gemini | `https://generativelanguage.googleapis.com/v1beta` | Gemini |

## Repo layout

```
plugin-vba/    The CorelDRAW macro (v1)
schemas/       layout.schema.json — the LLM/renderer contract
examples/      hand-written layout JSON files
docs/          install + provider setup
plan.md        full design + roadmap
CLAUDE.md      working notes for AI-assisted development
```

## Roadmap

See [`plan.md`](plan.md) for the detailed plan. High level:

- **v0.1 (MVP)**: business card, OpenAI-compatible adapter, settings panel.
- **v0.2**: flyers, T-shirts, recolor panel, multiple variations.
- **v0.3+**: VSTA C# port, AI image backgrounds, CSV batch, brand profiles.

## Contributing

Issues and PRs welcome. The most useful contributions today:

- New layout primitives (ellipse, line, group) — schema + renderer + example.
- Provider adapters that don't fit OpenAI-compatible.
- Layout templates / example prompts.
- Docs for provider setup gotchas.

## License

MIT — see [`LICENSE`](LICENSE).
