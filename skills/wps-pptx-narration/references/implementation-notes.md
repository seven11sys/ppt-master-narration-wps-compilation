# Implementation evidence and boundaries

## What was compared

The project supplies two three-slide decks:

- `example/example.pptx`: generated PowerPoint-native source.
- `example/example-wps-compalition.pptx`: manually changed so narration autoplays in WPS.

Both files were expanded as OOXML packages and compared part by part and as parsed XML trees. The converter's output timing tree matches the manual reference on all three slides, including time-node identifiers, row nesting, conditions, command duration, target shape IDs, and audio-node attributes.

## Verified existing-animation transformation

For a slide with an existing main animation sequence, the manual WPS reference does the following:

1. Finds the top-level animation-row list under the main sequence's `onBegin` anchor.
2. Inserts a new first wrapper row with `delay="0"`.
3. Places one `presetClass="mediacall"` row inside it, containing `cmd="playFrom(0.0)"`, `dur="1"`, and a target matching the narration audio shape.
4. Shifts the former first row and every subsequent `p:cTn@id` by three, updating `p:tn@val` references consistently.
5. Sets the narration `p:cMediaNode@showWhenStopped` to `0`, changes its plain start delay to `indefinite`, and adds an `onStopAudio` end condition targeting the slide.

The converter follows this shape exactly. Its semantic fingerprint removes the dedicated media branch, canonicalizes time-node IDs and references, and requires all pre-existing animation structure and behavior to match the input.

## Difference from the forked repository

The `seven11sys/ppt-master` `wps-compatible` branch inserts the media call into the original first delay-zero wrapper and allocates its IDs after the existing maximum. That is not the same tree produced by the supplied manual WPS edit. This skill instead follows the manual reference's dedicated first wrapper and ordered ID shift.

The fork contributed important prior work: explicit `mediacall` playback, narration start/end ownership, namespace preservation, conservative timing-tree recognition, and an audio-only anchor chain. See `THIRD_PARTY_NOTICES.md`.

## Audio-only fallback

The supplied sample has object animations on every slide, so it does not directly verify slides whose timing root contains only narration audio. For those slides, the converter uses the fork's reported WPS-verified structure: a new `mainSeq`, an `onBegin` anchor, a plain delay-zero wrapper, and a media-call row inserted before the existing audio node. This path has synthetic structural and idempotence tests, but not a local hand-edited WPS reference deck.

If an audio-only WPS-edited pair becomes available, compare it before changing this fallback.

## Intentionally ignored WPS save noise

The hand-edited file also differs in document properties, thumbnail, presentation settings, slide master, view properties, and two hard-coded page-number text strings. These changes are unrelated to narration autoplay and are not reproduced.

Only `ppt/slides/slideN.xml` entries are changed. All other package entries are copied byte-for-byte with their original ZIP metadata.

## Known limits

- Fixes embedded slide narration autoplay only.
- Does not correct fonts, text metrics, layout, animation pacing, effects, transitions, or audio/object-animation synchronization differences.
- Rejects slides with multiple `p:audio` timing nodes because the intended narration is ambiguous.
- Rejects unrecognized main-sequence structures rather than rebuilding them.
- Does not require PowerPoint, WPS, third-party Python packages, or network access.

## Regression command

Run from the project root:

```bash
PYTHONPYCACHEPREFIX=/tmp/wps-pptx-narration-pycache \
python3 -m unittest discover \
  -s skills/wps-pptx-narration/tests -v
```

The tests verify the supplied manual timing trees, non-slide byte identity, idempotence, and the synthetic audio-only branch.
