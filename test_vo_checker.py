#!/usr/bin/env python3
"""
Automated test suite for VO Script QC Checker.
Tests:
  1. Pure-stdlib .docx e-learning script parser (metadata tables, VA notes,
     Script column extraction, merged & unmerged section banners, tracked deletions).
  2. .txt and manual text fallback parsing.
  3. Normalization & difflib.SequenceMatcher diff engine (CHANGED, MISSED, EXTRA,
     [MM:SS.s] timestamps, punctuation/apostrophe handling).
  4. Standalone HTML report generation.
  5. Live localhost HTTP server endpoints (health, multipart .docx upload, report export).
"""

from __future__ import annotations

import io
import json
import threading
import unittest
import urllib.request
import zipfile
from http.server import ThreadingHTTPServer

import vo_checker as vc


def _w_p(text: str, deleted: str = "") -> str:
    del_xml = f"<w:del><w:r><w:delText>{deleted}</w:delText></w:r></w:del>" if deleted else ""
    return f'<w:p><w:r><w:t xml:space="preserve">{text}</w:t></w:r>{del_xml}</w:p>'


def _w_tc(paragraphs: list[str], grid_span: int = 1) -> str:
    span_xml = f'<w:tcPr><w:gridSpan w:val="{grid_span}"/></w:tcPr>' if grid_span > 1 else ""
    return f"<w:tc>{span_xml}{''.join(paragraphs)}</w:tc>"


def _w_tr(cells: list[str]) -> str:
    return f"<w:tr>{''.join(cells)}</w:tr>"


def build_sample_elearning_docx() -> bytes:
    """
    Build a realistic e-learning .docx template matching the user's exact specification:
    - Top metadata table (Video Title, VO length, Date, Video Code, Mode, Status)
    - Bulleted voice-actor pronunciation notes above the main script table
    - Main script table with columns: #, VSB row, Script, Target, Notes
    - Section divider banner rows (HOOK, INTRO, SCREENCAST, SUMMARY, OUTRO)
    - Dialogue rows with curly apostrophes, multi-paragraph cells, and a tracked deletion
    """
    metadata_table = (
        "<w:tbl>"
        + _w_tr([_w_tc([_w_p("Video Title")]), _w_tc([_w_p("Intro to Cloud Security")])])
        + _w_tr([_w_tc([_w_p("VO length")]), _w_tc([_w_p("03:30")])])
        + _w_tr([_w_tc([_w_p("Date")]), _w_tc([_w_p("2026-12-12")])])
        + _w_tr([_w_tc([_w_p("Video Code")]), _w_tc([_w_p("CS-101-V2")])])
        + _w_tr([_w_tc([_w_p("Mode")]), _w_tc([_w_p("Screencast + Talking Head")])])
        + _w_tr([_w_tc([_w_p("Status")]), _w_tc([_w_p("Ready for VO")])])
        + "</w:tbl>"
    )

    va_notes = (
        _w_p("Voice Actor Notes:")
        + _w_p("• Pronounce SQL as 'sequel' and API as 'A-P-I'.")
        + _w_p("• Keep an energetic, friendly e-learning tone.")
    )

    script_table = (
        "<w:tbl>"
        # Header row
        + _w_tr(
            [
                _w_tc([_w_p("#")]),
                _w_tc([_w_p("VSB row")]),
                _w_tc([_w_p("Script")]),
                _w_tc([_w_p("Target")]),
                _w_tc([_w_p("Notes")]),
            ]
        )
        # Merged banner row: HOOK
        + _w_tr([_w_tc([_w_p("HOOK")], grid_span=5)])
        # Dialogue row 1 (includes curly apostrophe and tracked deletion)
        + _w_tr(
            [
                _w_tc([_w_p("1")]),
                _w_tc([_w_p("VSB-01")]),
                _w_tc(
                    [
                        _w_p(
                            "Welcome! If you\u2019ve ever wondered how cloud teams protect data, you\u2019re in the right place.",
                            deleted="OLD DELETED PHRASE",
                        )
                    ]
                ),
                _w_tc([_w_p("0:08")]),
                _w_tc([_w_p("Smile on 'Welcome'")]),
            ]
        )
        # Unmerged banner row: INTRO
        + _w_tr(
            [
                _w_tc([_w_p("")]),
                _w_tc([_w_p("")]),
                _w_tc([_w_p("INTRO")]),
                _w_tc([_w_p("")]),
                _w_tc([_w_p("")]),
            ]
        )
        # Dialogue row 2 (multi-paragraph cell)
        + _w_tr(
            [
                _w_tc([_w_p("2")]),
                _w_tc([_w_p("VSB-02")]),
                _w_tc(
                    [
                        _w_p("In this lesson, we\u2019ll configure role-based access control."),
                        _w_p("It\u2019s faster than managing individual user permissions."),
                    ]
                ),
                _w_tc([_w_p("0:12")]),
                _w_tc([_w_p("Pause briefly before second sentence")]),
            ]
        )
        # Merged banner row: SCREENCAST
        + _w_tr([_w_tc([_w_p("SCREENCAST")], grid_span=5)])
        # Dialogue row 3
        + _w_tr(
            [
                _w_tc([_w_p("3")]),
                _w_tc([_w_p("VSB-03")]),
                _w_tc([_w_p("Click Settings, then choose Security Policies to create a new role.")]),
                _w_tc([_w_p("0:09")]),
                _w_tc([_w_p("Highlight Settings menu")]),
            ]
        )
        # Unmerged banner row: SUMMARY
        + _w_tr(
            [
                _w_tc([_w_p("")]),
                _w_tc([_w_p("")]),
                _w_tc([_w_p("SUMMARY")]),
                _w_tc([_w_p("")]),
                _w_tc([_w_p("")]),
            ]
        )
        # Merged banner row: OUTRO
        + _w_tr([_w_tc([_w_p("OUTRO")], grid_span=5)])
        # Dialogue row 4
        + _w_tr(
            [
                _w_tc([_w_p("4")]),
                _w_tc([_w_p("VSB-04")]),
                _w_tc([_w_p("Thanks for watching, and see you in the next module!")]),
                _w_tc([_w_p("0:05")]),
                _w_tc([_w_p("Fade music up")]),
            ]
        )
        + "</w:tbl>"
    )

    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f"<w:body>{metadata_table}{va_notes}{script_table}</w:body>"
        "</w:document>"
    )

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("word/document.xml", doc_xml.encode("utf-8"))
    return buf.getvalue()


def _w_p_styled(text: str, style: str = "") -> str:
    ppr = f'<w:pPr><w:pStyle w:val="{style}"/></w:pPr>' if style else ""
    return f'<w:p>{ppr}<w:r><w:t xml:space="preserve">{text}</w:t></w:r></w:p>'


def build_sample_talking_head_docx() -> bytes:
    """
    Build a realistic Talking-Head / Narrative .docx script with:
    - A 2-row metadata banner table at the top (should be ignored)
    - Top title banner: '(WHY) VIDEO | A Day in the Life of an Azure Databricks Data Engineer (4 min)'
    - Standalone section labels (Hook, Body, Wrap-Up, Key Takeaways, CTA, B-Roll, Visual, Notes)
    - Stage directions ([Cut to B-roll], (Pause))
    - Short Word Heading without terminal punctuation ('Morning Workflow')
    - Spoken paragraphs including a short sentence with terminal punctuation ("It's the data.")
    """
    banner_table = (
        "<w:tbl>"
        + _w_tr([_w_tc([_w_p("Course")]), _w_tc([_w_p("Azure Databricks Fundamentals")])])
        + _w_tr([_w_tc([_w_p("Video Code")]), _w_tc([_w_p("ADB-TH-01")])])
        + "</w:tbl>"
    )

    body_paragraphs = "".join(
        [
            _w_p_styled("(WHY) VIDEO | A Day in the Life of an Azure Databricks Data Engineer (4 min)", "Title"),
            _w_p_styled("Hook", "Heading2"),
            _w_p("Ever wonder what actually keeps modern AI teams moving fast?"),
            _w_p("It\u2019s the data."),
            _w_p("[Cut to B-roll]"),
            _w_p_styled("Body", "Heading2"),
            _w_p_styled("Morning Workflow", "Heading3"),
            _w_p("Every morning, a data engineer checks incoming pipelines in Azure Databricks."),
            _w_p("(Pause)"),
            _w_p("Visual"),
            _w_p("They validate bronze tables, refine silver transformations, and publish gold datasets for analytics."),
            _w_p("B-Roll"),
            _w_p("Notes"),
            _w_p_styled("Wrap-Up", "Heading2"),
            _w_p("Key Takeaways"),
            _w_p("When your data foundation is reliable, every downstream dashboard and model becomes effortless."),
            _w_p("CTA"),
            _w_p("Let\u2019s dive into the workspace and see how it all fits together!"),
        ]
    )

    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f"<w:body>{banner_table}{body_paragraphs}</w:body>"
        "</w:document>"
    )

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("word/document.xml", doc_xml.encode("utf-8"))
    return buf.getvalue()


class TestVOScriptQCChecker(unittest.TestCase):
    def test_docx_parser_extracts_only_script_dialogue(self) -> None:
        docx_bytes = build_sample_elearning_docx()
        parsed = vc.parse_docx_bytes(docx_bytes, filename="CS-101_Script.docx")

        self.assertEqual(parsed.tables_matched, 1)
        self.assertEqual(parsed.layout_mode, "vsb_table")
        self.assertEqual(parsed.rows_extracted, 4)
        self.assertEqual(parsed.warnings, [])

        # Confirm skipped banners
        self.assertEqual(parsed.skipped_banners, ["HOOK", "INTRO", "SCREENCAST", "SUMMARY", "OUTRO"])

        # Confirm metadata, VA notes, other columns, banners, and tracked deletions are excluded
        for forbidden in [
            "Video Title",
            "Intro to Cloud Security",
            "CS-101-V2",
            "Pronounce SQL",
            "VSB-01",
            "Smile on",
            "Highlight Settings",
            "HOOK",
            "SCREENCAST",
            "OUTRO",
            "OLD DELETED PHRASE",
        ]:
            self.assertNotIn(forbidden, parsed.text)

        # Confirm expected dialogue is intact with curly apostrophes normalized
        self.assertIn("you've ever wondered", parsed.text)
        self.assertIn("role-based access control", parsed.text)
        self.assertIn("Click Settings, then choose Security Policies", parsed.text)
        self.assertIn("see you in the next module!", parsed.text)
        self.assertGreater(parsed.word_count, 40)

    def test_talking_head_docx_parser_extracts_spoken_paragraphs(self) -> None:
        docx_bytes = build_sample_talking_head_docx()
        parsed = vc.parse_docx_bytes(docx_bytes, filename="ADB-TH-01_TalkingHead.docx")

        self.assertEqual(parsed.tables_matched, 0)
        self.assertEqual(parsed.layout_mode, "talking_head")
        self.assertEqual(parsed.rows_extracted, 6)
        self.assertEqual(parsed.warnings, [])

        # Non-spoken titles, section labels, stage directions, short headings, and metadata table must be excluded
        for forbidden in [
            "(WHY) VIDEO",
            "(4 min)",
            "Azure Databricks Fundamentals",
            "ADB-TH-01",
            "Hook",
            "Body",
            "Wrap-Up",
            "Key Takeaways",
            "CTA",
            "B-Roll",
            "Visual",
            "Notes",
            "[Cut to B-roll]",
            "(Pause)",
            "Morning Workflow",
        ]:
            self.assertNotIn(forbidden, parsed.text)

        # All genuine spoken paragraphs (including short sentence "It's the data.") must be preserved
        self.assertIn("Ever wonder what actually keeps modern AI teams moving fast?", parsed.text)
        self.assertIn("It's the data.", parsed.text)
        self.assertIn("Every morning, a data engineer checks incoming pipelines in Azure Databricks.", parsed.text)
        self.assertIn("bronze tables, refine silver transformations, and publish gold datasets", parsed.text)
        self.assertIn("When your data foundation is reliable", parsed.text)
        self.assertIn("Let's dive into the workspace and see how it all fits together!", parsed.text)

        # Verify /api/parse-script reports talking_head layout_mode cleanly
        boundary = "----VOQCTalkingHeadBoundary"
        multipart_body = (
            f"--{boundary}\r\n"
            'Content-Disposition: form-data; name="script_file"; filename="talking_head.docx"\r\n'
            "Content-Type: application/vnd.openxmlformats-officedocument.wordprocessingml.document\r\n\r\n"
        ).encode("utf-8") + docx_bytes + f"\r\n--{boundary}--\r\n".encode("utf-8")

        status, _, body = self._invoke_handler(
            "POST",
            "/api/parse-script",
            body=multipart_body,
            headers={"Content-Type": f"multipart/form-data; boundary={boundary}"},
        )
        self.assertEqual(status, 200)
        api_res = json.loads(body.decode("utf-8"))
        self.assertEqual(api_res["layout_mode"], "talking_head")
        self.assertEqual(api_res["rows_extracted"], 6)
        self.assertIn("It's the data.", api_res["text"])
        self.assertGreater(len(api_res["skipped_banners"]), 8)

        # Verify UI contains the Talking-Head Script extraction badge string
        status, _, html_body = self._invoke_handler("GET", "/")
        self.assertEqual(status, 200)
        self.assertIn("Talking-Head Script", html_body.decode("utf-8"))

    def test_normalization_and_exact_match(self) -> None:
        script_tokens = vc.tokenize_text("Hello, world! Don\u2019t forget real-time QC checks.")
        vo_words = [
            {"word": "hello", "start": 0.0, "end": 0.4},
            {"word": "world", "start": 0.4, "end": 0.8},
            {"word": "don't", "start": 0.9, "end": 1.2},
            {"word": "forget", "start": 1.2, "end": 1.6},
            {"word": "real", "start": 1.6, "end": 1.9},
            {"word": "time", "start": 1.9, "end": 2.2},
            {"word": "QC", "start": 2.2, "end": 2.5},
            {"word": "checks.", "start": 2.5, "end": 2.9},
        ]
        vo_tokens = vc.tokenize_whisper_words(vo_words)
        diff = vc.compute_diff(script_tokens, vo_tokens)

        self.assertEqual(diff["summary"]["total_mismatches"], 0)
        self.assertEqual(diff["summary"]["accuracy_percent"], 100.0)

    def test_diff_engine_changed_missed_extra_and_timestamps(self) -> None:
        docx_bytes = build_sample_elearning_docx()
        parsed = vc.parse_docx_bytes(docx_bytes, filename="sample.docx")
        script_tokens = vc.tokenize_text(parsed.text)

        # Simulate a VO transcript with:
        #   - CHANGED: "protect" -> "secure"
        #   - MISSED: "individual"
        #   - EXTRA: "really" inserted before "faster"
        vo_raw_words = []
        t = 0.5
        for tok in script_tokens:
            if tok.norm == "protect":
                vo_raw_words.append({"word": "secure", "start": t, "end": t + 0.4})
                t += 0.45
                continue
            if tok.norm == "individual":
                # Omitted by voice actor
                continue
            if tok.norm == "faster":
                vo_raw_words.append({"word": "really", "start": t, "end": t + 0.3})
                t += 0.35
            vo_raw_words.append({"word": tok.raw, "start": t, "end": t + 0.35})
            t += 0.4

        vo_tokens = vc.tokenize_whisper_words(vo_raw_words)
        diff = vc.compute_diff(script_tokens, vo_tokens)

        self.assertEqual(diff["summary"]["total_mismatches"], 3)
        self.assertEqual(diff["summary"]["changed_count"], 1)
        self.assertEqual(diff["summary"]["missed_count"], 1)
        self.assertEqual(diff["summary"]["extra_count"], 1)

        kinds = [m["kind"] for m in diff["mismatches"]]
        self.assertEqual(kinds, ["CHANGED", "EXTRA", "MISSED"])

        # Verify CHANGED
        m_changed = diff["mismatches"][0]
        self.assertEqual(m_changed["script_text"].lower(), "protect")
        self.assertEqual(m_changed["vo_text"].lower(), "secure")
        self.assertRegex(m_changed["timestamp_formatted"], r"^\[\d{2}:\d{2}\.\d\]$")

        # Verify EXTRA
        m_extra = diff["mismatches"][1]
        self.assertEqual(m_extra["vo_text"].lower(), "really")
        self.assertEqual(m_extra["script_text"], "")

        # Verify MISSED has non-zero anchored timestamp
        m_missed = diff["mismatches"][2]
        self.assertEqual(m_missed["script_text"].lower(), "individual")
        self.assertEqual(m_missed["vo_text"], "")
        self.assertGreater(m_missed["timestamp"], 0.0)

        # Verify HTML report generation contains all key elements
        report_payload = {
            "meta": {
                "script_name": parsed.filename,
                "audio_name": "CS-101_VO_Take1.wav",
                "model": "medium.en",
                "duration": round(t, 2),
                "duration_formatted": vc.format_timestamp(t),
                "elapsed_seconds": 4.2,
                "generated_at": "2026-12-12 18:10:00",
            },
            "script": {
                "text": parsed.text,
                "skipped_banners": parsed.skipped_banners,
            },
            "transcript": " ".join(w["word"] for w in vo_raw_words),
            "summary": diff["summary"],
            "mismatches": diff["mismatches"],
        }
        report_html = vc.generate_html_report(report_payload)
        self.assertIn("<!DOCTYPE html>", report_html)
        self.assertIn("badge-critical", report_html)
        self.assertIn("WRONG WORD", report_html)
        self.assertIn("MISSED", report_html)
        self.assertIn("badge-extra", report_html)
        self.assertIn("#b91c1c", report_html)
        self.assertIn("#fee2e2", report_html)
        self.assertIn("#b45309", report_html)
        self.assertIn("#fef3c7", report_html)
        self.assertIn(m_changed["timestamp_formatted"], report_html)
        self.assertIn("CS-101_VO_Take1.wav", report_html)

    def test_smart_noise_filtering_auto_ignores_spacing_camelcase_and_numbers(self) -> None:
        """
        Verify auto-ignoring of:
          - CamelCase / compound spacing: EvaluateStaging -> evaluate staging, set up -> setup,
            life cycle -> lifecycle, productionTag -> production tag,
            systemPromptFile -> system prompt file, DeployProduction -> deploy production
          - Decimal & number normalization: 5.0 -> 5 0, 4.62 -> 4 62, eight -> 8
        """
        script = (
            "Run EvaluateStaging to set up the life cycle with productionTag, "
            "systemPromptFile, and DeployProduction version 5.0 or 4.62 across eight nodes."
        )
        spoken_words = [
            "Run", "evaluate", "staging", "to", "setup", "the", "lifecycle", "with",
            "production", "tag", "system", "prompt", "file", "and", "deploy", "production",
            "version", "5", "0", "or", "4", "62", "across", "8", "nodes.",
        ]
        vo_raw = [{"word": w, "start": i * 0.3, "end": i * 0.3 + 0.25} for i, w in enumerate(spoken_words)]

        script_tokens = vc.tokenize_text(script)
        vo_tokens = vc.tokenize_whisper_words(vo_raw)
        diff = vc.compute_diff(script_tokens, vo_tokens)

        self.assertEqual(diff["summary"]["total_mismatches"], 0)
        self.assertEqual(diff["summary"]["critical_count"], 0)
        self.assertEqual(diff["summary"]["accuracy_percent"], 100.0)
        # Minor formatting differences are still captured for the optional toggle (off by default)
        self.assertGreaterEqual(diff["summary"]["ignored_formatting_count"], 7)

    def test_three_tier_severity_red_critical_extra_and_minor_phonetic(self) -> None:
        """
        Verify 3-tier severity classification:
          - CRITICAL (RED): real word mistakes ('lab -> tab', 'controlled -> control') and MISSED words
          - EXTRA (Green/Blue): unscripted extra words ('+set')
          - MINOR (Muted Amber/Gray): close phonetic/acronym spellings ('YAML -> VIAML')
          - Adjacent compound spacing + real mistake ('set up lab' -> 'setup tab') isolates ONLY 'lab -> tab'
        """
        script = "First set up lab in a controlled pipeline using YAML with clear rules now."
        spoken_words = [
            "First", "setup", "tab", "in", "a", "control", "pipeline", "using", "VIAML", "with", "set", "clear", "rules",
        ]
        vo_raw = [{"word": w, "start": i * 0.4, "end": i * 0.4 + 0.35} for i, w in enumerate(spoken_words)]

        diff = vc.compute_diff(vc.tokenize_text(script), vc.tokenize_whisper_words(vo_raw))
        mismatches = diff["mismatches"]

        # Expected mismatches:
        # 1. lab -> tab (CHANGED, CRITICAL) — 'set up' -> 'setup' must be auto-ignored!
        # 2. +set (EXTRA, EXTRA)
        # 3. controlled -> control (CHANGED, CRITICAL)
        # 4. YAML -> VIAML (CHANGED, MINOR)
        # 5. now (MISSED, CRITICAL)
        by_key = {(m["script_text"].lower(), m["vo_text"].lower()): m for m in mismatches}

        self.assertIn(("lab", "tab"), by_key)
        self.assertEqual(by_key[("lab", "tab")]["severity"], "CRITICAL")
        self.assertEqual(by_key[("lab", "tab")]["kind"], "CHANGED")

        self.assertIn(("controlled", "control"), by_key)
        self.assertEqual(by_key[("controlled", "control")]["severity"], "CRITICAL")
        self.assertEqual(by_key[("controlled", "control")]["kind"], "CHANGED")

        self.assertIn(("", "set"), by_key)
        self.assertEqual(by_key[("", "set")]["severity"], "EXTRA")
        self.assertEqual(by_key[("", "set")]["kind"], "EXTRA")

        self.assertIn(("yaml", "viaml"), by_key)
        self.assertEqual(by_key[("yaml", "viaml")]["severity"], "MINOR")
        self.assertEqual(by_key[("yaml", "viaml")]["kind"], "CHANGED")

        self.assertIn(("now", ""), by_key)
        self.assertEqual(by_key[("now", "")]["severity"], "CRITICAL")
        self.assertEqual(by_key[("now", "")]["kind"], "MISSED")

        # 'set up' -> 'setup' was cleanly peeled off and auto-ignored
        self.assertEqual(diff["summary"]["critical_count"], 3)
        self.assertEqual(diff["summary"]["extra_count"], 1)
        self.assertEqual(diff["summary"]["minor_count"], 1)
        self.assertEqual(diff["summary"]["ignored_formatting_count"], 1)

    def test_red_wrong_words_vs_orange_pronunciation_variants(self) -> None:
        """
        Verify exact Red (CRITICAL) vs Orange (MINOR / PRONUNCIATION) classification:
          - RED (CRITICAL): lab -> tab, port -> part, stage -> state, pull -> push,
            start -> stop, role -> rule, controlled -> control, approve -> improve
          - ORANGE (MINOR): YAML -> VIAML, Azure -> Azur, Klaviyo -> Clavio,
            kubectl -> cube control, trigger -> triggers, configure -> configured
        """
        red_pairs = [
            ("lab", "tab"),
            ("port", "part"),
            ("stage", "state"),
            ("pull", "push"),
            ("start", "stop"),
            ("role", "rule"),
            ("controlled", "control"),
            ("approve", "improve"),
        ]
        for expected, spoken in red_pairs:
            diff = vc.compute_diff(
                vc.tokenize_text(f"Please check {expected} carefully."),
                vc.tokenize_whisper_words(
                    [
                        {"word": "Please", "start": 0.0, "end": 0.3},
                        {"word": "check", "start": 0.3, "end": 0.6},
                        {"word": spoken, "start": 0.6, "end": 1.0},
                        {"word": "carefully.", "start": 1.0, "end": 1.4},
                    ]
                ),
            )
            self.assertEqual(len(diff["mismatches"]), 1, f"Failed for {expected} -> {spoken}")
            m = diff["mismatches"][0]
            self.assertEqual(m["severity"], "CRITICAL", f"Expected CRITICAL (Red) for {expected} -> {spoken}")
            self.assertEqual(m["kind"], "CHANGED")

        orange_pairs = [
            ("YAML", ["VIAML"]),
            ("Azure", ["Azur"]),
            ("Klaviyo", ["Clavio"]),
            ("kubectl", ["cube", "control"]),
            ("trigger", ["triggers"]),
            ("configure", ["configured"]),
        ]
        for expected, spoken_list in orange_pairs:
            vo_words = [{"word": "Open", "start": 0.0, "end": 0.3}]
            t = 0.3
            for w in spoken_list:
                vo_words.append({"word": w, "start": t, "end": t + 0.3})
                t += 0.3
            vo_words.append({"word": "today.", "start": t, "end": t + 0.3})

            diff = vc.compute_diff(
                vc.tokenize_text(f"Open {expected} today."),
                vc.tokenize_whisper_words(vo_words),
            )
            self.assertEqual(len(diff["mismatches"]), 1, f"Failed for {expected} -> {spoken_list}")
            m = diff["mismatches"][0]
            self.assertEqual(m["severity"], "MINOR", f"Expected MINOR (Orange) for {expected} -> {spoken_list}")
            self.assertEqual(m["kind"], "CHANGED")

        # Verify UI markup exposes Red (WRONG WORD / MISSED) and Orange (PRONUNCIATION) labels & hex colors
        status, _, body = self._invoke_handler("GET", "/")
        self.assertEqual(status, 200)
        ui_html = body.decode("utf-8")
        self.assertIn("WRONG WORD", ui_html)
        self.assertIn("PRONUNCIATION", ui_html)
        self.assertIn("#fef3c7", ui_html)
        self.assertIn("#b45309", ui_html)
        self.assertIn("#fee2e2", ui_html)
        self.assertIn("#b91c1c", ui_html)

    def test_about_modal_and_version_pill_markup(self) -> None:
        status, _, body = self._invoke_handler("GET", "/")
        self.assertEqual(status, 200)
        html_text = body.decode("utf-8")

        # Version pill next to header title (v1.0.2)
        self.assertIn('id="versionPill"', html_text)
        self.assertIn(">v1.0.2<", html_text)
        # Hidden About modal dialog with required metadata & credits
        self.assertIn('id="aboutModal"', html_text)
        self.assertIn("display: none;", html_text)
        self.assertIn("rgba(0, 0, 0, 0.55)", html_text)
        self.assertIn("VO Script QC Checker", html_text)
        self.assertIn("Local AI-assisted voiceover &amp; script validation tool", html_text)
        self.assertIn("Version 1.0.2 · Build 03", html_text)
        self.assertIn("Developed by Praveen Nu", html_text)
        self.assertIn("Ansrsource India Pvt Ltd", html_text)
        self.assertIn('id="aboutCloseBtn"', html_text)
        # Progress card Cancel button
        self.assertIn('id="cancelBtn"', html_text)
        # Toggle for minor spacing/number differences (off by default — no 'checked' attr)
        self.assertIn('<input type="checkbox" id="toggleMinorFormatting" />', html_text)

    def test_safe_stdio_fallback_and_hf_env(self) -> None:
        import os
        import sys

        self.assertEqual(os.environ.get("HF_HUB_DISABLE_XET"), "1")
        self.assertEqual(os.environ.get("HF_HUB_ENABLE_HF_TRANSFER"), "0")

        orig_out, orig_err = sys.stdout, sys.stderr
        try:
            sys.stdout = None
            sys.stderr = None
            vc.ensure_safe_stdio()
            self.assertIsNotNone(sys.stdout)
            self.assertIsNotNone(sys.stderr)
            self.assertFalse(sys.stdout.isatty())
            self.assertFalse(sys.stderr.isatty())
            self.assertEqual(sys.stdout.encoding, "utf-8")
            self.assertEqual(sys.stderr.errors, "replace")
            self.assertEqual(sys.stdout.write("hello"), 5)
            self.assertEqual(sys.stdout.buffer.write(b"bytes"), 5)
            sys.stdout.flush()
            sys.stderr.flush()
        finally:
            sys.stdout = orig_out
            sys.stderr = orig_err

    def test_bundled_model_discovery_download_progress_and_cancel(self) -> None:
        import sys
        import tempfile
        from pathlib import Path

        # 1. Bundled model discovery via sys._MEIPASS/models/base.en
        with tempfile.TemporaryDirectory() as tmp:
            model_dir = Path(tmp) / "models" / "base.en"
            model_dir.mkdir(parents=True)
            (model_dir / "model.bin").write_bytes(b"fake-ct2-model")

            orig_meipass = getattr(sys, "_MEIPASS", None)
            try:
                sys._MEIPASS = tmp
                found = vc.find_bundled_model_dir("base.en")
                self.assertIsNotNone(found)
                self.assertEqual(found.resolve(), model_dir.resolve())
                self.assertIn("base.en", vc.get_bundled_model_names())
            finally:
                if orig_meipass is None:
                    delattr(sys, "_MEIPASS")
                else:
                    sys._MEIPASS = orig_meipass

        # 2. Custom tqdm_class live MB progress (5% -> 35%) + cancellation
        updates = []
        cancel_ev = threading.Event()
        tqdm_cls = vc._make_download_tqdm_class(
            "medium.en",
            progress_cb=lambda stage, msg, pct: updates.append((stage, msg, pct)),
            cancel_event=cancel_ev,
        )
        total_bytes = 100 * 1024 * 1024  # 100 MB
        with tqdm_cls(total=total_bytes, unit="B", desc="model.bin") as bar:
            bar.update(50 * 1024 * 1024)
            self.assertTrue(any("50%" in msg and "MB" in msg for _, msg, _ in updates))
            self.assertTrue(any(5 <= pct <= 35 for _, _, pct in updates))
            cancel_ev.set()
            with self.assertRaises(vc.JobCancelledError):
                bar.update(1024)

        # 3. HTTP POST /api/jobs/<job_id>/cancel endpoint
        job_id = vc.JOBS.create()
        status, _, body = self._invoke_handler("POST", f"/api/jobs/{job_id}/cancel")
        self.assertEqual(status, 200)
        data = json.loads(body.decode("utf-8"))
        self.assertEqual(data["status"], "cancelled")
        self.assertEqual(vc.JOBS.get(job_id)["status"], "cancelled")
        self.assertTrue(vc.JOBS.get_cancel_event(job_id).is_set())

    def test_timestamp_formatting(self) -> None:
        self.assertEqual(vc.format_timestamp(0.0), "[00:00.0]")
        self.assertEqual(vc.format_timestamp(5.26), "[00:05.3]")
        self.assertEqual(vc.format_timestamp(75.34), "[01:15.3]")
        self.assertEqual(vc.format_timestamp(605.99), "[10:06.0]")

    def _invoke_handler(
        self,
        method: str,
        path: str,
        body: bytes = b"",
        headers: dict[str, str] | None = None,
    ) -> tuple[int, dict[str, str], bytes]:
        """Invoke VOQCHandler directly over an in-memory socket pair (works offline/sandboxed)."""
        hdrs = dict(headers or {})
        if body and "Content-Length" not in hdrs:
            hdrs["Content-Length"] = str(len(body))
        raw_req = (
            f"{method} {path} HTTP/1.1\r\n"
            + "Host: 127.0.0.1:8765\r\n"
            + "".join(f"{k}: {v}\r\n" for k, v in hdrs.items())
            + "\r\n"
        ).encode("utf-8") + body

        response_buf = io.BytesIO()

        class _FakeSocket:
            def __init__(self, incoming: bytes, outgoing: io.BytesIO) -> None:
                self._in = io.BytesIO(incoming)
                self._out = outgoing

            def makefile(self, mode: str, *_args, **_kwargs):
                return self._in if "r" in mode else self._out

            def sendall(self, data: bytes) -> None:
                self._out.write(data)

            def close(self) -> None:
                pass

        class _FakeServer:
            server_name = "127.0.0.1"
            server_port = 8765

        fake_sock = _FakeSocket(raw_req, response_buf)
        vc.VOQCHandler(fake_sock, ("127.0.0.1", 54321), _FakeServer())

        raw_resp = response_buf.getvalue()
        head, _, resp_body = raw_resp.partition(b"\r\n\r\n")
        head_lines = head.decode("utf-8", errors="replace").split("\r\n")
        status_code = int(head_lines[0].split()[1])
        resp_headers: dict[str, str] = {}
        for ln in head_lines[1:]:
            if ":" in ln:
                k, v = ln.split(":", 1)
                resp_headers[k.strip().lower()] = v.strip()
        return status_code, resp_headers, resp_body

    def test_http_handler_endpoints(self) -> None:
        # 1. GET /
        status, _, body = self._invoke_handler("GET", "/")
        self.assertEqual(status, 200)
        html_text = body.decode("utf-8")
        self.assertIn("VO Script QC Checker", html_text)
        self.assertIn("medium.en", html_text)
        self.assertIn("Export HTML Report", html_text)

        # 2. GET /api/health
        status, _, body = self._invoke_handler("GET", "/api/health")
        self.assertEqual(status, 200)
        health = json.loads(body.decode("utf-8"))
        self.assertEqual(health["status"], "ok")
        self.assertEqual(health["default_model"], "medium.en")

        # 3. POST /api/parse-script with multipart .docx upload
        boundary = "----VOQCTestBoundary12345"
        docx_bytes = build_sample_elearning_docx()
        multipart_body = (
            f"--{boundary}\r\n"
            'Content-Disposition: form-data; name="script_file"; filename="lesson.docx"\r\n'
            "Content-Type: application/vnd.openxmlformats-officedocument.wordprocessingml.document\r\n\r\n"
        ).encode("utf-8") + docx_bytes + f"\r\n--{boundary}--\r\n".encode("utf-8")

        status, _, body = self._invoke_handler(
            "POST",
            "/api/parse-script",
            body=multipart_body,
            headers={"Content-Type": f"multipart/form-data; boundary={boundary}"},
        )
        self.assertEqual(status, 200)
        parsed = json.loads(body.decode("utf-8"))
        self.assertEqual(parsed["source_type"], "docx")
        self.assertEqual(parsed["rows_extracted"], 4)
        self.assertEqual(parsed["skipped_banners"], ["HOOK", "INTRO", "SCREENCAST", "SUMMARY", "OUTRO"])
        self.assertGreater(parsed["word_count"], 40)

        # 4. POST /api/parse-script with .txt upload
        txt_body = (
            f"--{boundary}\r\n"
            'Content-Disposition: form-data; name="script_file"; filename="notes.txt"\r\n'
            "Content-Type: text/plain\r\n\r\n"
            "Welcome to the module. Let's get started!"
            f"\r\n--{boundary}--\r\n"
        ).encode("utf-8")
        status, _, body = self._invoke_handler(
            "POST",
            "/api/parse-script",
            body=txt_body,
            headers={"Content-Type": f"multipart/form-data; boundary={boundary}"},
        )
        self.assertEqual(status, 200)
        parsed_txt = json.loads(body.decode("utf-8"))
        self.assertEqual(parsed_txt["source_type"], "txt")
        self.assertEqual(parsed_txt["word_count"], 7)

        # 5. GET /api/report/<job_id>
        job_id = vc.JOBS.create()
        vc.JOBS.complete(
            job_id,
            {
                "meta": {
                    "script_name": "lesson.docx",
                    "audio_name": "take1.wav",
                    "model": "medium.en",
                    "duration_formatted": "[00:12.0]",
                    "elapsed_seconds": 1.1,
                    "generated_at": "2026-12-12 18:10:00",
                },
                "script": {"text": "Hello world", "skipped_banners": ["HOOK"]},
                "transcript": "Hello world",
                "summary": {
                    "script_word_count": 2,
                    "vo_word_count": 2,
                    "matched_word_count": 2,
                    "accuracy_percent": 100.0,
                    "total_mismatches": 0,
                    "changed_count": 0,
                    "missed_count": 0,
                    "extra_count": 0,
                },
                "mismatches": [],
            },
        )
        status, resp_headers, body = self._invoke_handler("GET", f"/api/report/{job_id}")
        self.assertEqual(status, 200)
        self.assertIn("attachment", resp_headers.get("content-disposition", ""))
        self.assertIn("100% Match", body.decode("utf-8"))


if __name__ == "__main__":
    unittest.main(verbosity=2)
