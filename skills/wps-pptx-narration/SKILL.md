---
name: wps-pptx-narration
description: Convert narrated PPTX files into separate WPS-compatible copies whose embedded slide narration starts automatically. Use for the specific WPS narration-autoplay problem; do not use as a general font, layout, transition, or animation compatibility fixer.
---

# WPS PPTX Narration

Use the bundled standard-library converter for deterministic PPTX package edits:

```bash
python3 scripts/convert_wps_narration.py /path/to/input.pptx
```

The default output is `/path/to/input-wps.pptx`. The input must remain unchanged.

## Workflow

1. Confirm that the requested issue is embedded slide narration failing to autoplay in WPS. If the user asks for broader WPS compatibility, explain this skill's narrow boundary before proceeding.
2. When diagnosis is useful, inspect without writing:

   ```bash
   python3 scripts/convert_wps_narration.py /path/to/input.pptx --check
   ```

3. Convert to a new file. Use `-o` when the user supplied a destination. Never pass `--overwrite` unless the user explicitly authorized replacing that exact output.
4. Report the output path and the counts of patched, already-compatible, and skipped slides. Treat any converter error as a failed conversion; do not claim partial success.

The converter intentionally fails on ambiguous audio timing trees instead of guessing. A slide without narration is safely skipped. A deck with no narrated slides produces no output.

## Evidence and maintenance

For ordinary conversion, run the script without reading its implementation. When changing, auditing, or diagnosing the transformation, read [references/implementation-notes.md](references/implementation-notes.md) first. That reference distinguishes behavior verified against the supplied hand-edited WPS deck from the lower-confidence audio-only fallback.

Keep [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md) with redistributed copies or packaged executables.
