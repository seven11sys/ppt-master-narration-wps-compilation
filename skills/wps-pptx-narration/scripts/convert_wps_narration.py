#!/usr/bin/env python3
"""Create a WPS-compatible copy of a narrated PPTX.

The converter is intentionally narrow: it makes embedded slide narration
start automatically in WPS by adding an explicit media-call row to each
narrated slide's timing tree. It does not attempt general PowerPoint/WPS
layout, font, transition, or animation compatibility.

The existing-sequence transformation follows a hand-edited WPS reference
deck: a dedicated media row is inserted before the original first animation
row, and existing time-node identifiers are shifted consistently. The
audio-only fallback is based on the verified anchor-chain structure from
PPT Master's WPS compatibility work. See the skill's implementation notes
and third-party notices for provenance.
"""

from __future__ import annotations

import argparse
import copy
import hashlib
import io
import json
import os
import re
import sys
import tempfile
import zipfile
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Iterable
from xml.etree import ElementTree as ET
from xml.sax.saxutils import quoteattr


PML_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
P = f"{{{PML_NS}}}"
MC = f"{{{MC_NS}}}"
DEFAULT_SUFFIX = "-wps"
MAX_UNSIGNED_INT = 4_294_967_295

SLIDE_RE = re.compile(r"^ppt/slides/slide([1-9][0-9]*)\.xml$")
XML_DECL_RE = re.compile(br"\s*(<\?xml[^?]*\?>)")


class CompatibilityError(ValueError):
    """Raised when a deck cannot be converted without guessing."""


@dataclass(frozen=True)
class SlideResult:
    number: int
    status: str
    detail: str


@dataclass(frozen=True)
class ConversionReport:
    input: str
    output: str | None
    wrote_output: bool
    patched_slides: int
    already_compatible_slides: int
    skipped_slides: int
    slides: tuple[SlideResult, ...]


def _qn(namespace: str, tag: str) -> str:
    return f"{{{namespace}}}{tag}"


def _first_child(parent: ET.Element, tag: str) -> ET.Element | None:
    return next((child for child in parent if child.tag == tag), None)


def _direct_children(parent: ET.Element, tag: str) -> list[ET.Element]:
    return [child for child in parent if child.tag == tag]


def _namespace_bindings(xml_data: bytes) -> dict[str, str]:
    bindings: dict[str, str] = {}
    for _event, (prefix, uri) in ET.iterparse(
        io.BytesIO(xml_data), events=("start-ns",)
    ):
        bindings[prefix or ""] = uri
    return bindings


def _register_source_namespaces(xml_data: bytes) -> dict[str, str]:
    bindings = _namespace_bindings(xml_data)
    for prefix, uri in bindings.items():
        if prefix == "xml":
            continue
        try:
            ET.register_namespace(prefix, uri)
        except (AttributeError, ValueError):
            continue
    return bindings


def _required_mce_prefixes(root: ET.Element) -> set[str]:
    required = set(str(root.get(_qn(MC_NS, "Ignorable")) or "").split())
    for choice in root.iter(_qn(MC_NS, "Choice")):
        required.update(str(choice.get("Requires") or "").split())
    return {prefix for prefix in required if prefix}


def _inject_namespace_declarations(
    xml_data: bytes,
    *,
    bindings: dict[str, str],
    prefixes: Iterable[str],
) -> bytes:
    text = xml_data.decode("utf-8")
    declaration_end = text.find("?>")
    root_start = text.find("<", declaration_end + 2 if declaration_end >= 0 else 0)
    root_end = text.find(">", root_start)
    if root_start < 0 or root_end < 0:
        raise CompatibilityError("unable to locate the slide XML root element")

    opening = text[root_start:root_end]
    additions: list[str] = []
    for prefix in sorted(set(prefixes)):
        uri = bindings.get(prefix)
        if not uri:
            raise CompatibilityError(
                f"MCE prefix {prefix!r} has no namespace binding in source XML"
            )
        if re.search(rf"\bxmlns:{re.escape(prefix)}\s*=", opening):
            continue
        additions.append(f" xmlns:{prefix}={quoteattr(uri)}")
    if additions:
        text = text[:root_end] + "".join(additions) + text[root_end:]
    return text.encode("utf-8")


def _parse_source_xml(xml_data: bytes) -> ET.Element:
    _register_source_namespaces(xml_data)
    try:
        return ET.fromstring(xml_data)
    except ET.ParseError as exc:
        raise CompatibilityError(f"invalid slide XML: {exc}") from exc


def _serialize_source_xml(root: ET.Element, source_xml: bytes) -> bytes:
    bindings = _register_source_namespaces(source_xml)
    required = _required_mce_prefixes(root)
    body = ET.tostring(root, encoding="utf-8", xml_declaration=False)
    declaration_match = XML_DECL_RE.match(source_xml)
    declaration = (
        declaration_match.group(1)
        if declaration_match
        else b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    )
    serialized = declaration + body
    serialized = _inject_namespace_declarations(
        serialized,
        bindings=bindings,
        prefixes=required,
    )
    output_bindings = _namespace_bindings(serialized)
    missing = sorted(prefix for prefix in required if prefix not in output_bindings)
    if missing:
        raise CompatibilityError(
            "serialized slide lost required MCE prefixes: " + ", ".join(missing)
        )
    try:
        ET.fromstring(serialized)
    except ET.ParseError as exc:
        raise CompatibilityError(f"serialized slide XML is invalid: {exc}") from exc
    return serialized


def _plain_zero_delay(time_node: ET.Element) -> bool:
    conditions = _first_child(time_node, _qn(PML_NS, "stCondLst"))
    if conditions is None:
        return False
    return any(
        condition.tag == _qn(PML_NS, "cond")
        and condition.get("delay") == "0"
        and condition.get("evt") is None
        for condition in conditions
    )


def _audio_shape_id(audio: ET.Element) -> str:
    target = audio.find(f"{P}cMediaNode/{P}tgtEl/{P}spTgt")
    shape_id = target.get("spid") if target is not None else None
    if not shape_id:
        raise CompatibilityError("narration audio has no target shape id")
    return shape_id


def _already_has_media_call(root: ET.Element, shape_id: str) -> bool:
    for node in root.iter(_qn(PML_NS, "cTn")):
        if node.get("presetClass") != "mediacall":
            continue
        command = node.find(f"{P}childTnLst/{P}cmd")
        target = node.find(
            f"{P}childTnLst/{P}cmd/{P}cBhvr/{P}tgtEl/{P}spTgt"
        )
        if (
            command is not None
            and command.get("cmd") == "playFrom(0.0)"
            and target is not None
            and target.get("spid") == shape_id
        ):
            return True
    return False


def _audio_node_is_explicitly_controlled(audio: ET.Element) -> bool:
    media_node = _first_child(audio, _qn(PML_NS, "cMediaNode"))
    if media_node is None or media_node.get("showWhenStopped") != "0":
        return False
    timing = _first_child(media_node, _qn(PML_NS, "cTn"))
    if timing is None:
        return False
    start_list = _first_child(timing, _qn(PML_NS, "stCondLst"))
    has_indefinite_start = start_list is not None and any(
        condition.tag == _qn(PML_NS, "cond")
        and condition.get("evt") is None
        and condition.get("delay") == "indefinite"
        for condition in start_list
    )
    end_list = _first_child(timing, _qn(PML_NS, "endCondLst"))
    has_stop = end_list is not None and any(
        condition.tag == _qn(PML_NS, "cond")
        and condition.get("evt") == "onStopAudio"
        for condition in end_list
    )
    return has_indefinite_start and has_stop


def _all_time_node_ids(root: ET.Element) -> list[int]:
    result: list[int] = []
    for node in root.iter(_qn(PML_NS, "cTn")):
        raw = node.get("id")
        if raw is None:
            raise CompatibilityError("a p:cTn time node has no id")
        try:
            value = int(raw)
        except ValueError as exc:
            raise CompatibilityError(f"invalid time-node id: {raw!r}") from exc
        if not 0 <= value <= MAX_UNSIGNED_INT:
            raise CompatibilityError(f"time-node id is out of range: {value}")
        result.append(value)
    return result


def _validate_unique_time_node_ids(root: ET.Element) -> None:
    ids = _all_time_node_ids(root)
    if len(ids) != len(set(ids)):
        duplicates = sorted({value for value in ids if ids.count(value) > 1})
        raise CompatibilityError(
            "duplicate time-node ids: " + ", ".join(map(str, duplicates))
        )


def _shift_time_node_ids(root: ET.Element, first_id: int, delta: int) -> None:
    ids = _all_time_node_ids(root)
    mapping = {value: value + delta for value in ids if value >= first_id}
    if mapping and max(mapping.values()) > MAX_UNSIGNED_INT:
        raise CompatibilityError("time-node ids would exceed OOXML limits")

    for node in root.iter(_qn(PML_NS, "cTn")):
        value = int(str(node.get("id")))
        if value in mapping:
            node.set("id", str(mapping[value]))
    for reference in root.iter(_qn(PML_NS, "tn")):
        raw = reference.get("val")
        if raw is None:
            continue
        try:
            value = int(raw)
        except ValueError:
            continue
        if value in mapping:
            reference.set("val", str(mapping[value]))
    _validate_unique_time_node_ids(root)


def _media_call_row(
    shape_id: str,
    media_id: int,
    command_id: int,
    *,
    reference_style: bool = False,
) -> ET.Element:
    row = ET.Element(_qn(PML_NS, "par"))
    time_node = ET.SubElement(
        row,
        _qn(PML_NS, "cTn"),
        {
            "id": str(media_id),
            "presetID": "1",
            "presetClass": "mediacall",
            "presetSubtype": "0",
            "fill": "hold",
            "nodeType": "afterEffect",
        },
    )
    conditions = ET.SubElement(time_node, _qn(PML_NS, "stCondLst"))
    ET.SubElement(conditions, _qn(PML_NS, "cond"), {"delay": "0"})
    children = ET.SubElement(time_node, _qn(PML_NS, "childTnLst"))
    command = ET.SubElement(
        children,
        _qn(PML_NS, "cmd"),
        {"type": "call", "cmd": "playFrom(0.0)"},
    )
    behavior = ET.SubElement(command, _qn(PML_NS, "cBhvr"))
    if reference_style:
        behavior.set("additive", "base")
    ET.SubElement(
        behavior,
        _qn(PML_NS, "cTn"),
        {
            "id": str(command_id),
            "dur": "indefinite" if reference_style else "1",
            "fill": "hold",
        },
    )
    target = ET.SubElement(behavior, _qn(PML_NS, "tgtEl"))
    ET.SubElement(target, _qn(PML_NS, "spTgt"), {"spid": shape_id})
    return row


def _media_wrapper_row(shape_id: str, base_id: int) -> ET.Element:
    """Build the dedicated first timeline row observed in the WPS sample."""
    row = ET.Element(_qn(PML_NS, "par"))
    wrapper = ET.SubElement(
        row,
        _qn(PML_NS, "cTn"),
        {"id": str(base_id), "fill": "hold"},
    )
    conditions = ET.SubElement(wrapper, _qn(PML_NS, "stCondLst"))
    ET.SubElement(conditions, _qn(PML_NS, "cond"), {"delay": "0"})
    children = ET.SubElement(wrapper, _qn(PML_NS, "childTnLst"))
    children.append(_media_call_row(shape_id, base_id + 1, base_id + 2))
    return row


def _audio_only_sequence(shape_id: str, base_id: int) -> ET.Element:
    """Build the WPS anchor chain used when a slide has narration only."""
    sequence = ET.Element(
        _qn(PML_NS, "seq"), {"concurrent": "1", "nextAc": "seek"}
    )
    main = ET.SubElement(
        sequence,
        _qn(PML_NS, "cTn"),
        {"id": str(base_id), "dur": "indefinite", "nodeType": "mainSeq"},
    )
    main_children = ET.SubElement(main, _qn(PML_NS, "childTnLst"))

    anchor = ET.SubElement(main_children, _qn(PML_NS, "par"))
    anchor_node = ET.SubElement(
        anchor,
        _qn(PML_NS, "cTn"),
        {"id": str(base_id + 1), "fill": "hold"},
    )
    anchor_conditions = ET.SubElement(anchor_node, _qn(PML_NS, "stCondLst"))
    ET.SubElement(
        anchor_conditions, _qn(PML_NS, "cond"), {"delay": "indefinite"}
    )
    begin = ET.SubElement(
        anchor_conditions,
        _qn(PML_NS, "cond"),
        {"evt": "onBegin", "delay": "0"},
    )
    ET.SubElement(begin, _qn(PML_NS, "tn"), {"val": str(base_id)})
    anchor_children = ET.SubElement(anchor_node, _qn(PML_NS, "childTnLst"))

    wrapper = ET.SubElement(anchor_children, _qn(PML_NS, "par"))
    wrapper_node = ET.SubElement(
        wrapper,
        _qn(PML_NS, "cTn"),
        {"id": str(base_id + 2), "fill": "hold"},
    )
    wrapper_conditions = ET.SubElement(wrapper_node, _qn(PML_NS, "stCondLst"))
    ET.SubElement(wrapper_conditions, _qn(PML_NS, "cond"), {"delay": "0"})
    wrapper_children = ET.SubElement(wrapper_node, _qn(PML_NS, "childTnLst"))
    wrapper_children.append(
        _media_call_row(
            shape_id,
            base_id + 3,
            base_id + 4,
            reference_style=True,
        )
    )

    previous = ET.SubElement(sequence, _qn(PML_NS, "prevCondLst"))
    previous_condition = ET.SubElement(
        previous,
        _qn(PML_NS, "cond"),
        {"evt": "onPrev", "delay": "0"},
    )
    previous_target = ET.SubElement(
        previous_condition, _qn(PML_NS, "tgtEl")
    )
    ET.SubElement(previous_target, _qn(PML_NS, "sldTgt"))

    following = ET.SubElement(sequence, _qn(PML_NS, "nextCondLst"))
    following_condition = ET.SubElement(
        following,
        _qn(PML_NS, "cond"),
        {"evt": "onNext", "delay": "0"},
    )
    following_target = ET.SubElement(
        following_condition, _qn(PML_NS, "tgtEl")
    )
    ET.SubElement(following_target, _qn(PML_NS, "sldTgt"))
    return sequence


def _patch_audio_node(audio: ET.Element) -> None:
    media_node = _first_child(audio, _qn(PML_NS, "cMediaNode"))
    if media_node is None:
        raise CompatibilityError("narration has no p:cMediaNode")
    media_node.set("showWhenStopped", "0")
    timing = _first_child(media_node, _qn(PML_NS, "cTn"))
    if timing is None:
        raise CompatibilityError("narration media node has no p:cTn")
    start_list = _first_child(timing, _qn(PML_NS, "stCondLst"))
    if start_list is None:
        raise CompatibilityError("narration media node has no start conditions")
    start = next(
        (
            condition
            for condition in _direct_children(start_list, _qn(PML_NS, "cond"))
            if condition.get("evt") is None
        ),
        None,
    )
    if start is None:
        raise CompatibilityError("narration has no plain start condition")
    start.set("delay", "indefinite")

    end_list = _first_child(timing, _qn(PML_NS, "endCondLst"))
    if end_list is None:
        end_list = ET.Element(_qn(PML_NS, "endCondLst"))
        timing.insert(list(timing).index(start_list) + 1, end_list)
    has_stop = any(
        condition.tag == _qn(PML_NS, "cond")
        and condition.get("evt") == "onStopAudio"
        for condition in end_list
    )
    if not has_stop:
        condition = ET.SubElement(
            end_list,
            _qn(PML_NS, "cond"),
            {"evt": "onStopAudio", "delay": "0"},
        )
        target = ET.SubElement(condition, _qn(PML_NS, "tgtEl"))
        ET.SubElement(target, _qn(PML_NS, "sldTgt"))


def _contains_media_call(element: ET.Element) -> bool:
    return any(
        node.get("presetClass") == "mediacall"
        for node in element.iter(_qn(PML_NS, "cTn"))
    )


def _is_media_only_subtree(element: ET.Element) -> bool:
    if not _contains_media_call(element):
        return False
    non_media_behaviors = {
        _qn(PML_NS, name)
        for name in (
            "anim",
            "animClr",
            "animEffect",
            "animMotion",
            "animRot",
            "animScale",
            "set",
        )
    }
    if any(node.tag in non_media_behaviors for node in element.iter()):
        return False
    preset_classes = {
        node.get("presetClass")
        for node in element.iter(_qn(PML_NS, "cTn"))
        if node.get("presetClass") is not None
    }
    return preset_classes <= {"mediacall"}


def _is_direct_media_call_row(element: ET.Element) -> bool:
    if element.tag != _qn(PML_NS, "par"):
        return False
    node = _first_child(element, _qn(PML_NS, "cTn"))
    return node is not None and node.get("presetClass") == "mediacall"


def _is_media_wrapper_row(element: ET.Element) -> bool:
    if element.tag != _qn(PML_NS, "par"):
        return False
    node = _first_child(element, _qn(PML_NS, "cTn"))
    if node is None or node.get("presetClass") is not None:
        return False
    children = _first_child(node, _qn(PML_NS, "childTnLst"))
    if children is None:
        return False
    rows = _direct_children(children, _qn(PML_NS, "par"))
    return len(rows) == 1 and _is_direct_media_call_row(rows[0])


def _remove_media_only_branches(root: ET.Element) -> None:
    for parent in list(root.iter()):
        for child in list(parent):
            removable_row = _is_direct_media_call_row(child) or _is_media_wrapper_row(
                child
            )
            removable_sequence = (
                child.tag == _qn(PML_NS, "seq")
                and _is_media_only_subtree(child)
            )
            if removable_row or removable_sequence:
                parent.remove(child)


def _animation_fingerprint(timing: ET.Element) -> str:
    projected = copy.deepcopy(timing)
    for parent in list(projected.iter()):
        for child in list(parent):
            if child.tag == _qn(PML_NS, "audio"):
                parent.remove(child)
    _remove_media_only_branches(projected)

    id_map: dict[str, str] = {}
    for index, node in enumerate(projected.iter(_qn(PML_NS, "cTn")), 1):
        raw = node.get("id")
        if raw is not None:
            id_map[raw] = f"node-{index}"

    def canonical(element: ET.Element) -> tuple[object, ...]:
        attributes: list[tuple[str, str]] = []
        for key, value in element.attrib.items():
            if element.tag == _qn(PML_NS, "cTn") and key == "id":
                continue
            if element.tag == _qn(PML_NS, "tn") and key == "val":
                value = id_map.get(value, f"unresolved-{value}")
            attributes.append((key, value))
        return (
            element.tag,
            tuple(sorted(attributes)),
            (element.text or "").strip(),
            tuple(canonical(child) for child in element),
        )

    digest_input = repr(canonical(projected)).encode("utf-8")
    return hashlib.sha256(digest_input).hexdigest()


def _main_sequence_rows(main_sequence: ET.Element) -> ET.Element:
    children = _first_child(main_sequence, _qn(PML_NS, "childTnLst"))
    if children is None:
        raise CompatibilityError("main sequence has no child timeline list")
    anchors = _direct_children(children, _qn(PML_NS, "par"))
    if len(anchors) != 1:
        raise CompatibilityError(
            "main sequence does not have one recognizable onBegin anchor"
        )
    anchor_node = _first_child(anchors[0], _qn(PML_NS, "cTn"))
    if anchor_node is None:
        raise CompatibilityError("main sequence anchor has no time node")
    conditions = _first_child(anchor_node, _qn(PML_NS, "stCondLst"))
    has_on_begin = conditions is not None and any(
        condition.tag == _qn(PML_NS, "cond")
        and condition.get("evt") == "onBegin"
        for condition in conditions
    )
    if not has_on_begin:
        raise CompatibilityError("main sequence anchor has no onBegin condition")
    rows = _first_child(anchor_node, _qn(PML_NS, "childTnLst"))
    if rows is None:
        raise CompatibilityError("main sequence anchor has no timeline rows")
    row_elements = _direct_children(rows, _qn(PML_NS, "par"))
    if not row_elements:
        raise CompatibilityError("main sequence contains no animation rows")
    first_node = _first_child(row_elements[0], _qn(PML_NS, "cTn"))
    if first_node is None or not _plain_zero_delay(first_node):
        raise CompatibilityError(
            "first animation row is not a recognizable delay=0 wrapper"
        )
    return rows


def _patch_existing_sequence(
    timing: ET.Element,
    main_sequence: ET.Element,
    audio: ET.Element,
    shape_id: str,
) -> str:
    before = _animation_fingerprint(timing)
    rows = _main_sequence_rows(main_sequence)
    original_rows = list(rows)
    first_node = _first_child(original_rows[0], _qn(PML_NS, "cTn"))
    if first_node is None or first_node.get("id") is None:
        raise CompatibilityError("first animation row has no time-node id")
    try:
        insertion_id = int(first_node.get("id", ""))
    except ValueError as exc:
        raise CompatibilityError("first animation row has an invalid id") from exc

    _shift_time_node_ids(timing, insertion_id, 3)
    rows.insert(0, _media_wrapper_row(shape_id, insertion_id))
    if list(rows)[1:] != original_rows:
        raise CompatibilityError("existing animation rows changed during insertion")
    _patch_audio_node(audio)
    _validate_unique_time_node_ids(timing)
    after = _animation_fingerprint(timing)
    if after != before:
        raise CompatibilityError(
            "existing object-animation semantics changed during conversion"
        )
    return "patched-existing-sequence"


def _patch_audio_only(
    timing: ET.Element,
    audio: ET.Element,
    shape_id: str,
) -> str:
    before = _animation_fingerprint(timing)
    roots = [
        node
        for node in timing.iter(_qn(PML_NS, "cTn"))
        if node.get("nodeType") == "tmRoot"
    ]
    if len(roots) != 1:
        raise CompatibilityError("audio-only timing tree has no unique tmRoot")
    children = _first_child(roots[0], _qn(PML_NS, "childTnLst"))
    if children is None or audio not in list(children):
        raise CompatibilityError(
            "audio-only narration is not a direct child of the timing root"
        )
    existing = list(children)
    base_id = max(_all_time_node_ids(timing), default=0) + 1
    if base_id + 4 > MAX_UNSIGNED_INT:
        raise CompatibilityError("time-node ids would exceed OOXML limits")
    audio_index = existing.index(audio)
    children.insert(audio_index, _audio_only_sequence(shape_id, base_id))
    if (
        list(children)[:audio_index] != existing[:audio_index]
        or list(children)[audio_index + 1 :] != existing[audio_index:]
    ):
        raise CompatibilityError(
            "existing audio-only timing children changed during insertion"
        )
    _patch_audio_node(audio)
    _validate_unique_time_node_ids(timing)
    after = _animation_fingerprint(timing)
    if after != before:
        raise CompatibilityError(
            "timing semantics changed while adding the audio-only sequence"
        )
    return "patched-audio-only"


def _patch_slide(source_xml: bytes) -> tuple[bytes | None, str, str]:
    root = _parse_source_xml(source_xml)
    if root.tag != _qn(PML_NS, "sld"):
        raise CompatibilityError("part is not a PresentationML slide")
    timings = _direct_children(root, _qn(PML_NS, "timing"))
    if not timings:
        return None, "skipped", "no timing tree"
    if len(timings) != 1:
        raise CompatibilityError("slide has multiple root timing trees")
    timing = timings[0]
    audios = list(timing.iter(_qn(PML_NS, "audio")))
    if not audios:
        return None, "skipped", "no narration audio"
    if len(audios) != 1:
        raise CompatibilityError(
            f"slide has {len(audios)} audio timing nodes; narration is ambiguous"
        )
    audio = audios[0]
    shape_id = _audio_shape_id(audio)
    if _already_has_media_call(timing, shape_id):
        if _audio_node_is_explicitly_controlled(audio):
            return None, "already-compatible", f"audio shape {shape_id}"
        raise CompatibilityError(
            "slide has a media-call row but incomplete audio start/end control"
        )

    _validate_unique_time_node_ids(timing)
    main_sequences = [
        node
        for node in timing.iter(_qn(PML_NS, "cTn"))
        if node.get("nodeType") == "mainSeq"
    ]
    if len(main_sequences) > 1:
        raise CompatibilityError("slide has multiple main animation sequences")
    if main_sequences:
        detail = _patch_existing_sequence(
            timing, main_sequences[0], audio, shape_id
        )
    else:
        detail = _patch_audio_only(timing, audio, shape_id)

    serialized = _serialize_source_xml(root, source_xml)
    return serialized, "patched", f"{detail}; audio shape {shape_id}"


def _slide_parts(names: Iterable[str]) -> list[tuple[int, str]]:
    parts: list[tuple[int, str]] = []
    for name in names:
        match = SLIDE_RE.match(name)
        if match:
            parts.append((int(match.group(1)), name))
    return sorted(parts)


def _validate_pptx_package(source: zipfile.ZipFile) -> None:
    name_list = source.namelist()
    names = set(name_list)
    if len(name_list) != len(names):
        raise CompatibilityError("PPTX contains duplicate ZIP entry names")
    required = {"[Content_Types].xml", "ppt/presentation.xml"}
    missing = sorted(required - names)
    if missing:
        raise CompatibilityError(
            "file is not a valid PPTX package; missing " + ", ".join(missing)
        )
    if not _slide_parts(names):
        raise CompatibilityError("PPTX contains no slides")
    bad = source.testzip()
    if bad is not None:
        raise CompatibilityError(f"PPTX contains a corrupt ZIP entry: {bad}")


def convert(
    input_path: Path,
    output_path: Path | None = None,
    *,
    overwrite: bool = False,
    check_only: bool = False,
) -> ConversionReport:
    input_path = input_path.expanduser().resolve()
    if not input_path.is_file():
        raise CompatibilityError(f"input file not found: {input_path}")
    if input_path.suffix.lower() != ".pptx":
        raise CompatibilityError(f"input must be a .pptx file: {input_path}")
    if not zipfile.is_zipfile(input_path):
        raise CompatibilityError(f"input is not a valid ZIP/PPTX file: {input_path}")

    resolved_output = (
        output_path.expanduser().resolve()
        if output_path is not None
        else input_path.with_name(input_path.stem + DEFAULT_SUFFIX + ".pptx")
    )
    if resolved_output == input_path:
        raise CompatibilityError("output path must differ from input path")
    if resolved_output.suffix.lower() != ".pptx":
        raise CompatibilityError(f"output must be a .pptx file: {resolved_output}")
    if not resolved_output.parent.is_dir():
        raise CompatibilityError(
            f"output directory does not exist: {resolved_output.parent}"
        )
    if resolved_output.exists() and not overwrite and not check_only:
        raise CompatibilityError(
            f"output already exists: {resolved_output} (use --overwrite to replace)"
        )

    changes: dict[str, bytes] = {}
    results: list[SlideResult] = []
    with zipfile.ZipFile(input_path, "r") as source:
        _validate_pptx_package(source)
        infos = source.infolist()
        original_data = {info.filename: source.read(info) for info in infos}
        for slide_number, name in _slide_parts(original_data):
            try:
                patched, status, detail = _patch_slide(original_data[name])
            except CompatibilityError as exc:
                raise CompatibilityError(f"slide {slide_number}: {exc}") from exc
            if patched is not None:
                changes[name] = patched
            results.append(SlideResult(slide_number, status, detail))

    patched_count = sum(result.status == "patched" for result in results)
    compatible_count = sum(
        result.status == "already-compatible" for result in results
    )
    skipped_count = sum(result.status == "skipped" for result in results)
    if patched_count == 0 and compatible_count == 0:
        raise CompatibilityError("no narrated slides were found")
    if patched_count == 0 and not check_only:
        raise CompatibilityError(
            "all narrated slides are already WPS-compatible; nothing to write"
        )

    wrote_output = False
    if not check_only and changes:
        temporary_path: Path | None = None
        try:
            with tempfile.NamedTemporaryFile(
                prefix=f".{resolved_output.stem}-",
                suffix=".tmp",
                dir=resolved_output.parent,
                delete=False,
            ) as handle:
                temporary_path = Path(handle.name)
            with zipfile.ZipFile(temporary_path, "w") as target:
                for info in infos:
                    target.writestr(
                        info,
                        changes.get(info.filename, original_data[info.filename]),
                    )
            with zipfile.ZipFile(temporary_path, "r") as verification:
                _validate_pptx_package(verification)
            if resolved_output.exists() and not overwrite:
                raise CompatibilityError(
                    f"output appeared during conversion: {resolved_output}"
                )
            os.replace(temporary_path, resolved_output)
            temporary_path = None
            wrote_output = True
        finally:
            if temporary_path is not None:
                try:
                    temporary_path.unlink()
                except FileNotFoundError:
                    pass

    return ConversionReport(
        input=str(input_path),
        output=None if check_only else str(resolved_output),
        wrote_output=wrote_output,
        patched_slides=patched_count,
        already_compatible_slides=compatible_count,
        skipped_slides=skipped_count,
        slides=tuple(results),
    )


def _print_report(report: ConversionReport, *, check_only: bool) -> None:
    for result in report.slides:
        print(f"slide{result.number}: {result.status} ({result.detail})")
    if check_only:
        print(
            "check complete: "
            f"{report.patched_slides} slide(s) would be patched, "
            f"{report.already_compatible_slides} already compatible, "
            f"{report.skipped_slides} skipped"
        )
    else:
        print(
            f"wrote {report.output}: {report.patched_slides} patched, "
            f"{report.already_compatible_slides} already compatible, "
            f"{report.skipped_slides} skipped"
        )


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description=(
            "Create a WPS-compatible copy of a narrated PPTX by making "
            "slide narration start automatically."
        )
    )
    parser.add_argument("pptx", type=Path, help="input narrated .pptx file")
    parser.add_argument("-o", "--output", type=Path, help="output .pptx path")
    parser.add_argument(
        "--overwrite", action="store_true", help="replace an existing output"
    )
    parser.add_argument(
        "--check",
        action="store_true",
        help="inspect and validate without writing an output file",
    )
    parser.add_argument(
        "--json", action="store_true", help="print the report as JSON"
    )
    args = parser.parse_args(argv)

    try:
        report = convert(
            args.pptx,
            args.output,
            overwrite=args.overwrite,
            check_only=args.check,
        )
    except (CompatibilityError, OSError, zipfile.BadZipFile) as exc:
        if args.json:
            print(json.dumps({"error": str(exc)}, ensure_ascii=False))
        else:
            print(f"Error: {exc}", file=sys.stderr)
        return 1

    if args.json:
        payload = asdict(report)
        print(json.dumps(payload, ensure_ascii=False, indent=2))
    else:
        _print_report(report, check_only=args.check)
    return 0


if __name__ == "__main__":
    sys.exit(main())
