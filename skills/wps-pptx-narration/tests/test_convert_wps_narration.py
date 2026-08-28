from __future__ import annotations

import importlib.util
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET


SKILL_ROOT = Path(__file__).resolve().parents[1]
PROJECT_ROOT = SKILL_ROOT.parents[1]
SCRIPT_PATH = SKILL_ROOT / "scripts" / "convert_wps_narration.py"
EXAMPLE_ORIGINAL = PROJECT_ROOT / "example" / "example.pptx"
EXAMPLE_MANUAL = PROJECT_ROOT / "example" / "example-wps-compalition.pptx"

SPEC = importlib.util.spec_from_file_location("convert_wps_narration", SCRIPT_PATH)
assert SPEC is not None and SPEC.loader is not None
CONVERTER = importlib.util.module_from_spec(SPEC)
sys.modules[SPEC.name] = CONVERTER
SPEC.loader.exec_module(CONVERTER)

PML_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
P = f"{{{PML_NS}}}"


def canonical(element: ET.Element) -> tuple[object, ...]:
    return (
        element.tag,
        tuple(sorted(element.attrib.items())),
        (element.text or "").strip(),
        tuple(canonical(child) for child in element),
    )


def slide_timing(data: bytes) -> ET.Element:
    root = ET.fromstring(data)
    timing = root.find(f"{P}timing")
    assert timing is not None
    return timing


class ExampleDeckTests(unittest.TestCase):
    def setUp(self) -> None:
        if not EXAMPLE_ORIGINAL.is_file() or not EXAMPLE_MANUAL.is_file():
            self.skipTest("project example PPTX pair is not available")

    def test_generated_timing_matches_manual_wps_reference(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            output = Path(directory) / "generated.pptx"
            report = CONVERTER.convert(EXAMPLE_ORIGINAL, output)
            self.assertEqual(report.patched_slides, 3)
            self.assertTrue(report.wrote_output)

            with zipfile.ZipFile(output) as generated, zipfile.ZipFile(
                EXAMPLE_MANUAL
            ) as manual:
                for number in range(1, 4):
                    name = f"ppt/slides/slide{number}.xml"
                    self.assertEqual(
                        canonical(slide_timing(generated.read(name))),
                        canonical(slide_timing(manual.read(name))),
                    )

    def test_non_slide_package_parts_are_byte_identical(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            output = Path(directory) / "generated.pptx"
            CONVERTER.convert(EXAMPLE_ORIGINAL, output)
            with zipfile.ZipFile(EXAMPLE_ORIGINAL) as original, zipfile.ZipFile(
                output
            ) as generated:
                self.assertEqual(original.namelist(), generated.namelist())
                for name in original.namelist():
                    if not name.startswith("ppt/slides/slide"):
                        self.assertEqual(original.read(name), generated.read(name))

    def test_generated_deck_is_idempotent(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            output = Path(directory) / "generated.pptx"
            CONVERTER.convert(EXAMPLE_ORIGINAL, output)
            report = CONVERTER.convert(output, check_only=True)
            self.assertEqual(report.patched_slides, 0)
            self.assertEqual(report.already_compatible_slides, 3)
            with self.assertRaisesRegex(
                CONVERTER.CompatibilityError, "already WPS-compatible"
            ):
                CONVERTER.convert(output, Path(directory) / "second.pptx")


class ExistingSequenceTests(unittest.TestCase):
    EXISTING_SEQUENCE_SLIDE = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:p="{PML_NS}">
  <p:cSld><p:spTree/></p:cSld>
  <p:timing>
    <p:tnLst>
      <p:par>
        <p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">
          <p:childTnLst>
            <p:seq concurrent="1" nextAc="seek">
              <p:cTn id="2" dur="indefinite" nodeType="mainSeq">
                <p:childTnLst>
                  <p:par>
                    <p:cTn id="3" fill="hold">
                      <p:stCondLst>
                        <p:cond delay="indefinite"/>
                        <p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond>
                      </p:stCondLst>
                      <p:childTnLst>
                        <p:par>
                          <p:cTn id="4" fill="hold">
                            <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                            <p:childTnLst>
                              <p:par>
                                <p:cTn id="5" presetID="10" presetClass="entr" presetSubtype="0" fill="hold" nodeType="afterEffect">
                                  <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                                  <p:childTnLst>
                                    <p:animEffect transition="in" filter="fade">
                                      <p:cBhvr>
                                        <p:cTn id="6" dur="300"/>
                                        <p:tgtEl><p:spTgt spid="9"/></p:tgtEl>
                                      </p:cBhvr>
                                    </p:animEffect>
                                  </p:childTnLst>
                                </p:cTn>
                              </p:par>
                            </p:childTnLst>
                          </p:cTn>
                        </p:par>
                      </p:childTnLst>
                    </p:cTn>
                  </p:par>
                </p:childTnLst>
              </p:cTn>
            </p:seq>
            <p:audio>
              <p:cMediaNode>
                <p:cTn id="7" fill="hold">
                  <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                </p:cTn>
                <p:tgtEl><p:spTgt spid="42"/></p:tgtEl>
              </p:cMediaNode>
            </p:audio>
          </p:childTnLst>
        </p:cTn>
      </p:par>
    </p:tnLst>
  </p:timing>
</p:sld>'''.encode("utf-8")

    def test_existing_sequence_gets_dedicated_first_media_row(self) -> None:
        patched, status, detail = CONVERTER._patch_slide(
            self.EXISTING_SEQUENCE_SLIDE
        )
        self.assertEqual(status, "patched")
        self.assertIn("patched-existing-sequence", detail)
        assert patched is not None
        root = ET.fromstring(patched)
        main = next(
            node
            for node in root.iter(f"{P}cTn")
            if node.get("nodeType") == "mainSeq"
        )
        anchor = main.find(f"{P}childTnLst/{P}par/{P}cTn")
        assert anchor is not None
        rows = anchor.find(f"{P}childTnLst")
        assert rows is not None
        row_ids = [
            row.find(f"{P}cTn").get("id")  # type: ignore[union-attr]
            for row in rows.findall(f"{P}par")
        ]
        self.assertEqual(row_ids, ["4", "7"])
        media = next(
            node
            for node in root.iter(f"{P}cTn")
            if node.get("presetClass") == "mediacall"
        )
        self.assertEqual(media.get("id"), "5")
        target = media.find(f"{P}childTnLst/{P}cmd/{P}cBhvr/{P}tgtEl/{P}spTgt")
        assert target is not None
        self.assertEqual(target.get("spid"), "42")
        self.assertEqual(
            sorted(int(node.get("id")) for node in root.iter(f"{P}cTn")),
            list(range(1, 11)),
        )


class AudioOnlyTests(unittest.TestCase):
    AUDIO_ONLY_SLIDE = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:p="{PML_NS}">
  <p:cSld><p:spTree/></p:cSld>
  <p:timing>
    <p:tnLst>
      <p:par>
        <p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">
          <p:childTnLst>
            <p:audio>
              <p:cMediaNode>
                <p:cTn id="2" fill="hold">
                  <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                </p:cTn>
                <p:tgtEl><p:spTgt spid="42"/></p:tgtEl>
              </p:cMediaNode>
            </p:audio>
          </p:childTnLst>
        </p:cTn>
      </p:par>
    </p:tnLst>
  </p:timing>
</p:sld>'''.encode("utf-8")

    def test_audio_only_slide_gets_anchor_chain(self) -> None:
        patched, status, detail = CONVERTER._patch_slide(self.AUDIO_ONLY_SLIDE)
        self.assertEqual(status, "patched")
        self.assertIn("patched-audio-only", detail)
        self.assertIsNotNone(patched)
        root = ET.fromstring(patched)
        main_sequences = [
            node
            for node in root.iter(f"{P}cTn")
            if node.get("nodeType") == "mainSeq"
        ]
        self.assertEqual(len(main_sequences), 1)
        media_calls = [
            node
            for node in root.iter(f"{P}cTn")
            if node.get("presetClass") == "mediacall"
        ]
        self.assertEqual(len(media_calls), 1)
        second, second_status, _ = CONVERTER._patch_slide(patched)
        self.assertIsNone(second)
        self.assertEqual(second_status, "already-compatible")

    def test_partial_media_patch_is_rejected(self) -> None:
        patched, _, _ = CONVERTER._patch_slide(self.AUDIO_ONLY_SLIDE)
        assert patched is not None
        root = ET.fromstring(patched)
        media_node = next(root.iter(f"{P}cMediaNode"))
        media_node.attrib.pop("showWhenStopped")
        incomplete = ET.tostring(root, encoding="utf-8", xml_declaration=True)
        with self.assertRaisesRegex(
            CONVERTER.CompatibilityError, "incomplete audio start/end control"
        ):
            CONVERTER._patch_slide(incomplete)


if __name__ == "__main__":
    unittest.main()
