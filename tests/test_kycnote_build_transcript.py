#!/usr/bin/env python3
"""
Acceptance tests for kycnote/scripts/build_transcript.py (2026-09-07) — an
existing call transcript (e.g. Aircall's auto-generated .txt) is now priority
one; falling back to Whisper-transcribing the raw recording only when no
transcript exists for that call. Never both (wasted Whisper work), never
neither silently (a call with no source at all is a hard stop, same as the
pre-existing "never synthesise from an empty transcript" rule).

Run: python3 tests/test_kycnote_build_transcript.py
"""
import os
import sys
import tempfile
from pathlib import Path
from unittest import mock

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "kycnote" / "scripts"))

# A realistic (de-identified) Aircall .txt sample — header + interleaved
# timestamp/speaker fragments that should consolidate into two turns.
_AIRCALL_SAMPLE = """Call with Jordan Example
Start time: Monday, September 7, 2026
Duration: 12 min 4s
Main agent: Thomas Strmecki
External user: Jordan Example

Transcription:
0s - Thomas Strmecki
Hi Jordan, thanks for
3s - Thomas Strmecki
jumping on the call today.
6s - Jordan Example
No worries, happy to be here.
"""


def test_parse_aircall_txt_consolidates_same_speaker_fragments(failures):
    import build_transcript as bt
    with tempfile.TemporaryDirectory() as tmp:
        path = os.path.join(tmp, "call_outbound_4117358288_2026-09-07_12-07.txt")
        with open(path, "w", encoding="utf-8") as f:
            f.write(_AIRCALL_SAMPLE)
        call_date, body = bt.parse_aircall_txt(path)
        if call_date != "7 September 2026":
            failures.append(f"expected the date from the filename, got {call_date!r}")
        lines = body.split("\n")
        if len(lines) != 2:
            failures.append(f"expected the two consecutive Thomas fragments "
                             f"consolidated into one turn (2 total lines), "
                             f"got {len(lines)}: {lines!r}")
        if not lines[0].startswith("Thomas Strmecki: Hi Jordan, thanks for jumping on the call today."):
            failures.append(f"expected consolidated first turn, got: {lines[0]!r}")
        if not lines[1].startswith("Jordan Example: No worries"):
            failures.append(f"expected the second speaker's turn, got: {lines[1]!r}")


def test_transcript_takes_priority_over_recording(failures):
    """When both a transcript and a recording exist for the same call, the
    transcript must be used and Whisper must NEVER be invoked."""
    import build_transcript as bt
    with tempfile.TemporaryDirectory() as tmp:
        txt_path = os.path.join(tmp, "call_outbound_1_2026-09-07_09-00.txt")
        with open(txt_path, "w", encoding="utf-8") as f:
            f.write(_AIRCALL_SAMPLE)
        rec_path = os.path.join(tmp, "call_outbound_1_2026-09-07_09-00.mp3")
        with open(rec_path, "wb") as f:
            f.write(b"fake audio bytes")

        def _whisper_must_not_be_called(*a, **kw):
            failures.append("Whisper was invoked even though a transcript "
                             "existed for this call — priority order is wrong")
            raise AssertionError("should not reach Whisper")

        with mock.patch.object(bt, "transcribe_recording", _whisper_must_not_be_called):
            text = bt.build_combined_transcript(
                [{"transcript": txt_path, "recording": rec_path}])
        if "Thomas Strmecki: Hi Jordan" not in text:
            failures.append(f"expected the transcript content in the output, "
                             f"got: {text!r}")


def test_falls_back_to_whisper_when_no_transcript_exists(failures):
    """A call with only a recording (no transcript available yet) must still
    produce a result, via Whisper."""
    import build_transcript as bt
    with tempfile.TemporaryDirectory() as tmp:
        rec_path = os.path.join(tmp, "call_outbound_2_2026-09-07_10-00.mp3")
        with open(rec_path, "wb") as f:
            f.write(b"fake audio bytes")

        calls = []

        def _fake_transcribe(path, model_name="small"):
            calls.append(path)
            return "7 September 2026", "This is the Whisper fallback transcript."

        with mock.patch.object(bt, "transcribe_recording", _fake_transcribe):
            text = bt.build_combined_transcript(
                [{"transcript": None, "recording": rec_path}])
        if rec_path not in calls:
            failures.append("expected Whisper fallback to be invoked on the recording")
        if "Whisper fallback transcript" not in text:
            failures.append(f"expected the Whisper result in the output, got: {text!r}")


def test_multi_call_labels_and_orders_correctly(failures):
    """A mix — one call with only a transcript, one with only a recording —
    combined in the supplied (oldest-first) order, each correctly sourced."""
    import build_transcript as bt
    with tempfile.TemporaryDirectory() as tmp:
        txt_path = os.path.join(tmp, "call_outbound_1_2026-09-05_09-00.txt")
        with open(txt_path, "w", encoding="utf-8") as f:
            f.write(_AIRCALL_SAMPLE)
        rec_path = os.path.join(tmp, "call_outbound_2_2026-09-07_10-00.mp3")
        with open(rec_path, "wb") as f:
            f.write(b"fake audio bytes")

        def _fake_transcribe(path, model_name="small"):
            return "7 September 2026", "Second call content."

        with mock.patch.object(bt, "transcribe_recording", _fake_transcribe):
            text = bt.build_combined_transcript(
                [{"transcript": txt_path, "recording": None},
                 {"transcript": None, "recording": rec_path}])
        if "--- Call 1 (5 September 2026) ---" not in text:
            failures.append(f"expected Call 1 labelled with the transcript's date, "
                             f"got: {text!r}")
        if "--- Call 2 (7 September 2026) ---" not in text:
            failures.append(f"expected Call 2 labelled correctly, got: {text!r}")
        if text.index("Call 1") > text.index("Call 2"):
            failures.append("calls are out of order")


def test_hard_stop_when_a_call_has_neither_source(failures):
    import build_transcript as bt
    try:
        bt.build_combined_transcript([{"transcript": None, "recording": None}])
        failures.append("expected a RuntimeError when a call has no source at all")
    except RuntimeError as e:
        if "neither" not in str(e).lower():
            failures.append(f"expected a clear 'neither source' message, got: {e!r}")


def test_hard_stop_on_missing_recording_file(failures):
    import build_transcript as bt
    try:
        bt.build_combined_transcript(
            [{"transcript": None, "recording": "/nonexistent/path.mp3"}])
        failures.append("expected a RuntimeError for a missing recording file")
    except RuntimeError as e:
        if "not found" not in str(e).lower():
            failures.append(f"expected a clear 'not found' message, got: {e!r}")


def test_cli_end_to_end(failures):
    """Real subprocess invocation of the CLI, matching how kycnote/SKILL.md's
    bash step actually calls this."""
    import subprocess
    import json as _json
    with tempfile.TemporaryDirectory() as tmp:
        txt_path = os.path.join(tmp, "call_outbound_1_2026-09-07_09-00.txt")
        with open(txt_path, "w", encoding="utf-8") as f:
            f.write(_AIRCALL_SAMPLE)
        manifest_path = os.path.join(tmp, "manifest.json")
        with open(manifest_path, "w", encoding="utf-8") as f:
            _json.dump([{"transcript": txt_path, "recording": None}], f)
        out_path = os.path.join(tmp, "transcript.txt")

        script = str(REPO_ROOT / "kycnote" / "scripts" / "build_transcript.py")
        r = subprocess.run([sys.executable, script, manifest_path, out_path],
                            capture_output=True, text=True)
        if r.returncode != 0:
            failures.append(f"CLI exited {r.returncode}, stderr: {r.stderr!r}")
            return
        if not os.path.exists(out_path):
            failures.append("expected the output transcript file to be written")
            return
        with open(out_path, encoding="utf-8") as f:
            content = f.read()
        if "Thomas Strmecki: Hi Jordan" not in content:
            failures.append(f"expected the parsed transcript content, got: {content!r}")


def main():
    failures = []
    test_parse_aircall_txt_consolidates_same_speaker_fragments(failures)
    test_transcript_takes_priority_over_recording(failures)
    test_falls_back_to_whisper_when_no_transcript_exists(failures)
    test_multi_call_labels_and_orders_correctly(failures)
    test_hard_stop_when_a_call_has_neither_source(failures)
    test_hard_stop_on_missing_recording_file(failures)
    test_cli_end_to_end(failures)

    if failures:
        print("FAIL: kycnote build_transcript acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: kycnote build_transcript acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
