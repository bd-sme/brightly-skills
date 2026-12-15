#!/usr/bin/env python3
"""
build_transcript.py — build kycnote's combined, labelled call transcript,
preferring an existing call transcript (e.g. Aircall's auto-generated .txt)
over transcribing the raw recording, per call.

WHY (2026-09-07): Aircall auto-generates a transcript for every call and syncs
it into the client's folder as a .txt file. Reading that directly is faster,
needs no ffmpeg/Whisper, and is generally more accurate than a local Whisper
pass. But not every call has one yet (Aircall sync lag, an older recording
predating the Aircall integration, a call recorded some other way) — so this
is priority-with-fallback, not a hard replacement: for EACH call, use its
Aircall transcript if one exists, otherwise fall back to Whisper-transcribing
its recording. Never both, never neither silently.

Each call source is a pair: {"transcript": path_or_None, "recording": path_or_None}
supplied oldest-first. At least one of the two must be present per call — Step 0
in kycnote/SKILL.md is responsible for resolving that pairing before this runs.

Output format matches what this skill's synthesis step (Step 3+) already
expects, unchanged whichever source produced it:
    --- Call 1 (7 September 2026) ---
    <consolidated turns or raw text>

    --- Call 2 (8 September 2026) ---
    ...
"""
import datetime
import json
import os
import re
import sys

_AIRCALL_DATE_RE = re.compile(r"(\d{4}-\d{2}-\d{2})")
_AIRCALL_START_TIME_RE = re.compile(r"Start time: \w+, (\w+ \d+, \d+)")
_AIRCALL_HEADER_RE = re.compile(r"^(\d+(?:min \d+)?s) - (.+)$", re.MULTILINE)


def _call_date_from_filename_or_content(path, content):
    """Aircall names transcripts call_{direction}_{phone}_{YYYY-MM-DD}_{HH-MM}.txt —
    prefer that date; fall back to the "Start time: ..." header inside the file
    itself, then to the file's own mtime, in that order."""
    basename = os.path.basename(path)
    m = _AIRCALL_DATE_RE.search(basename)
    if m:
        d = datetime.datetime.strptime(m.group(1), "%Y-%m-%d")
        return d.strftime("%d %B %Y").lstrip("0")
    m = _AIRCALL_START_TIME_RE.search(content)
    if m:
        try:
            d = datetime.datetime.strptime(m.group(1), "%B %d, %Y")
            return d.strftime("%d %B %Y").lstrip("0")
        except ValueError:
            pass
    try:
        d = datetime.datetime.fromtimestamp(os.path.getmtime(path))
        return d.strftime("%d %B %Y").lstrip("0")
    except OSError:
        return "date unknown"


def parse_aircall_txt(path):
    """Parse an Aircall .txt transcript into (call_date, consolidated_body).

    Format: a header block, then a "Transcription:" section of interleaved
    "{timestamp} - {Speaker Name}" / dialogue-line pairs. Consecutive fragments
    from the same speaker (Aircall splits on pauses, not sentences) are merged
    into single turns so the synthesis step reads coherent dialogue, not a
    stream of half-sentences."""
    with open(path, encoding="utf-8") as f:
        content = f.read()

    call_date = _call_date_from_filename_or_content(path, content)

    trans_match = re.search(r"Transcription:\s*\n(.*)", content, re.DOTALL)
    if not trans_match:
        return call_date, ""
    trans_body = trans_match.group(1).strip()

    matches = list(_AIRCALL_HEADER_RE.finditer(trans_body))
    dialogue = []
    for j, match in enumerate(matches):
        speaker = match.group(2).strip()
        start = match.end()
        end = matches[j + 1].start() if j + 1 < len(matches) else len(trans_body)
        text = trans_body[start:end].strip()
        if text:
            dialogue.append([speaker, text])

    consolidated = []
    for speaker, text in dialogue:
        if consolidated and consolidated[-1][0] == speaker:
            consolidated[-1][1] += " " + text
        else:
            consolidated.append([speaker, text])

    return call_date, "\n".join(f"{spk}: {txt}" for spk, txt in consolidated)


_whisper_model = None  # loaded at most once, only if a recording actually needs it


def transcribe_recording(path, model_name="small"):
    """Whisper-transcribe a raw recording. Loads the model lazily (only the
    first time this is actually needed — a run where every call already has an
    Aircall transcript never touches Whisper/ffmpeg at all) and reuses it
    across every recording in the same run."""
    global _whisper_model
    import whisper
    if _whisper_model is None:
        _whisper_model = whisper.load_model(model_name)
    result = _whisper_model.transcribe(path, language="en")
    text = (result.get("text") or "").strip()
    try:
        d = datetime.datetime.fromtimestamp(os.path.getmtime(path))
        call_date = d.strftime("%d %B %Y").lstrip("0")
    except OSError:
        call_date = "date unknown"
    return call_date, text


def build_combined_transcript(call_sources, whisper_model="small"):
    """call_sources: ordered (oldest-first) list of
    {"transcript": path_or_None, "recording": path_or_None}.
    Returns the combined labelled transcript text. Raises RuntimeError with a
    clear reason on any call that can't be resolved — never silently skips a
    call or fabricates content for it."""
    if not call_sources:
        raise RuntimeError("No call sources supplied.")

    parts = []
    for i, call in enumerate(call_sources, 1):
        transcript_path = call.get("transcript")
        recording_path = call.get("recording")

        if transcript_path:
            if not os.path.exists(transcript_path):
                raise RuntimeError(f"Call {i}: transcript not found: {transcript_path}")
            call_date, body = parse_aircall_txt(transcript_path)
            source = "transcript"
        elif recording_path:
            if not os.path.exists(recording_path):
                raise RuntimeError(f"Call {i}: recording not found: {recording_path}")
            call_date, body = transcribe_recording(recording_path, whisper_model)
            source = "recording (Whisper fallback — no transcript was available)"
        else:
            raise RuntimeError(f"Call {i}: neither a transcript nor a recording was supplied.")

        if not body.strip():
            raise RuntimeError(f"Call {i}: EMPTY transcript from {source} "
                                f"({transcript_path or recording_path}).")

        parts.append(f"--- Call {i} ({call_date}) ---\n{body}")
        print(f"Call {i}: {len(body)} chars, from {source}", file=sys.stderr, flush=True)

    return "\n\n".join(parts) + "\n"


def main():
    if len(sys.argv) != 3:
        sys.stderr.write(
            "Usage: build_transcript.py <call_sources.json> <out_path.txt>\n"
            "  call_sources.json: [{\"transcript\": path_or_null, "
            "\"recording\": path_or_null}, ...] oldest-first\n")
        sys.exit(2)
    manifest_path, out_path = sys.argv[1], sys.argv[2]
    with open(manifest_path, encoding="utf-8") as f:
        call_sources = json.load(f)
    try:
        text = build_combined_transcript(call_sources)
    except RuntimeError as e:
        sys.stderr.write(f"ERROR: {e}\n")
        sys.stderr.write(
            "STOP: do NOT synthesise a KYC note from a missing/empty transcript "
            "— a note built from no transcript would invent client statements. "
            "Fix the cause and re-run.\n")
        sys.exit(1)
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(text)
    print(f"Combined transcript saved to {out_path}", flush=True)


if __name__ == "__main__":
    main()
