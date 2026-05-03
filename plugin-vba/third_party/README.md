# third_party

External VBA modules DesignPrompt depends on. **Not committed to this repo** — fetched at install time so each project always pulls the upstream version.

## VBA-JSON (required for Sprint 3+)

JSON parser/serializer for VBA. Used by `LLMClient.bas` to parse LLM responses into the dict shape that `LayoutRenderer` consumes.

- **Project**: https://github.com/VBA-tools/VBA-JSON
- **License**: MIT
- **File needed**: `JsonConverter.bas`

### Install

1. Download the latest `JsonConverter.bas` from the [VBA-JSON releases](https://github.com/VBA-tools/VBA-JSON/releases).
2. Drop it into this folder as `plugin-vba/third_party/JsonConverter.bas`.
3. Import it into CorelDRAW's VBA editor alongside the DesignPrompt modules (see [`../README.md`](../README.md)).

`.gitignore` excludes `JsonConverter.bas` so contributors stay on whichever upstream version they choose.

### Why not vendor it?

VBA-JSON is small and stable, but vendoring it means we'd be responsible for tracking upstream fixes and license headers. Keeping it as a drop-in keeps the OSS dependency relationship clean.

### API used

The plugin uses two functions:

```vb
Set parsed = JsonConverter.ParseJson(jsonString)   ' returns Dictionary or Collection
jsonText = JsonConverter.ConvertToJson(value)      ' for outgoing requests
```

If you swap in a different JSON library, those are the only two surfaces to match.
