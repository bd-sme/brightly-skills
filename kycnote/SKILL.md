---
name: kycnote
description: >
  Produces a KYC (Know Your Client) File Note as a two-section Word document (.docx) for financial advice clients at Brightday / Bright Bay Australia. Reads a client's Excel fact finder and the call — an Aircall transcript when one exists, else the phone recording — then produces a polished KYC document saved directly to the client's SharePoint folder.

  Trigger on any of: "run kycnote on [client name]", "do the KYC for [name]", "write up the call", "prepare the file note", "KYC file note for [name]", "KYC [name]". When a client name is given, automatically search SharePoint for their folder — do not wait for the user to provide paths.
metadata:
  openclaw:
    os: ["darwin"]
    requires:
      bins: ["python3"]
---

# kycnote — KYC File Note Generator

Produces a two-section KYC Word document from a client fact finder (Excel) and the call (an Aircall transcript when one exists, else the phone recording via Whisper), saved directly to the client's SharePoint folder.

Scripts live at: `~/.openclaw/workspace/skills/kycnote/scripts/`

## Business context

- Adviser: Thomas Strmecki (Tom)
- Firm: Brightday (never "Bright Day" or "BrightDay")
- Licensee: Banyan Securities
- Platform: DASH
- Investment models: **Pearl Plus**, **Pearl X**, and **Pearl Lite**. Each has multiple sleeves (e.g. High Growth, Growth, Balanced, Moderate, Conservative). The sleeve selected depends on the client's assessed risk profile — do not infer the risk profile from the product name. Always take the risk profile directly from the conversation notes or adviser instruction.
- **Product selection logic** (apply in strict order):
  1. **Conversation notes (first source of truth)**: if the client's Conversation Notes file exists and contains a product recommendation (Pearl Plus, Pearl X, or Pearl Lite), use that product. Document this in `section1.paraplanning.further_notes` noting it was drawn from the conversation notes.
  2. **Adviser instruction override**: if the adviser's prompt or call transcript explicitly names a product, use that regardless of the logic below. Document the instruction in `section1.paraplanning.further_notes`.
  3. **Fallback — apply in order when no notes or instruction specifies a product**:
     - **Pearl Lite** — client has a balance under $70,000, OR does not want active management (i.e. wants a passive, low-intervention approach).
     - **Pearl Plus** — client is above $70,000 AND wants a more tailored approach that holds direct shares, wants regular rebalancing to try to stay ahead of the market, and has no issue with higher fees to accomplish this.
     - **Pearl X** — client is above $70,000 and does not meet the Pearl Plus criteria above (i.e. the default for clients above $70k who are cost-conscious or indifferent to active management intensity).
- Fee structure: Initial 3.3% of balance (capped at $4,950 for balances over $150k); ongoing 1.1% p.a.
- This document feeds downstream into the soatool skill (Statement of Advice).

---

## Step 0 — File discovery (when triggered with a client name)

When the user says "run kycnote on [client name]", find files automatically before doing anything else.

### SharePoint client folder

Search the SharePoint Client Folders for a folder matching the client's name. Clients sit under either `Current Clients\` or `New Business Clients\` — search both. Use a case-insensitive partial match on surname or first name.

- If no folder matches: tell the user and ask for the folder path.
- If multiple folders match: list them and ask which client.

⚠️ **OneDrive deadlock workaround:** OneDrive's file provider can enter a deadlock state where `ls` or `find` inside a folder returns "Resource deadlock avoided" (errno EDEADLK) even though files exist in the cloud. If this occurs on any folder during discovery, **before reporting the folder as empty, first run**: `open "<folder_path>"` to open it in Finder, wait ~5 seconds (e.g. `sleep 5`), then retry the listing. If the folder is inside a subfolder that also deadlocks, run `open` on that subfolder too. This trick forces OneDrive to download/hydrate the contents. Apply this to the client root, `Fact Finder/`, `Paraplanning/`, `Recordings/`, or any subfolder that deadlocks — do not give up after the first failed `ls`.

**Do not improvise low-level file-read workarounds** — neither raw Python `O_RDONLY`/`open()` hacks, nor a bare bash `ls`/`cp`/`cat` on a single guessed full path — to get past a cloud-only file. Both fail the same way on a perfectly healthy file that just needs hydration, and neither failure is evidence the file is actually missing. Use the folder nudge above (open the containing folder, wait, retry a real directory listing). `extract_fact_finder.py` also hydrates the fact finder automatically before reading it (via `onedrive_hydrate.py`) and prints a clear "cloud-only (OneDrive sync pending)" warning if it can't, so a dehydrated `.xlsx` fails loudly instead of silently — trust that signal over a raw path probe. Tip: pinning the shared template folders to "Always keep on this device" in Finder avoids the problem for files you control ahead of time.

### Fact finder

Once the client folder is found, look inside the `Fact Finder\` subfolder for the `.xlsx` file
(a directory listing/glob — never probe a single guessed full path with a direct `ls`/`cp`/`cat`;
see the warning below for why).

If there is no `Fact Finder\` subfolder or no `.xlsx` inside it, fall back to searching the BDM OneDrive fact finders folder.

⚠️ **Never conclude the Fact Finder is "inaccessible" from a raw `ls`/`cp` on a single
guessed path.** A direct-path probe fails on a perfectly fine file that's simply a
cloud-only OneDrive placeholder needing hydration — that failure is evidence you used
the wrong tool, not evidence the file is missing. The **only** way to determine
whether the Fact Finder is genuinely accessible is to run it through Step 2's
`extract_fact_finder.py`, which hydrates automatically (`onedrive_hydrate.py`) and
reports clearly if it truly can't get the bytes local. If a directory listing of the
`Fact Finder\` folder itself comes back empty or deadlocked, apply the OneDrive
deadlock workaround above (open the folder, wait, retry) before concluding it isn't
there. Do not raw-`cp` the file as a workaround, and do not skip straight to
"inaccessible" after one failed direct-path check — see Step 2 for what happens if it
genuinely can't be read even after this.

### Output path

The KYC file note saves at the **root of the client's SharePoint folder** — this is the folder found during client folder discovery above, **not** a subfolder within it (e.g. never inside `Fact Finder/`, `Paraplanning/`, etc.).

Construct the output path as:
```
[client_folder_root]/[Client Full Name] KYC File Note.docx
```

Where `[client_folder_root]` is the full path to the client's folder found in the discovery step above — for example:
```
~/Library/CloudStorage/OneDrive-brightday/Brightday Australia - Client Folders/New Business Clients/Emery Ellery/Emery Ellery KYC File Note.docx
```

⚠️ Do **not** derive the output path from the fact finder file's location. The fact finder may be inside a `Fact Finder/` subfolder — the KYC output goes one level up at the client folder root, not alongside the xlsx.

Confirm the resolved output path with the user before proceeding if it is unclear.

### Never overwrite a validated note — diff against it instead

**2026-09-02 (Workstream 6i, item 8):** if a KYC File Note already exists at the output path, check whether it carries recorded adviser corrections — either an explicit "Further notes from the conversation" / "Adviser instruction" section, or a corresponding `changelog.json` entry in the client's `Brightly/` folder with `resolved_by: "paraplanner_instruction"` or `"adviser_instruction"`. A note carrying those is **validated**: it reflects a human's deliberate, recorded correction to whatever the automated extraction produced, and a fresh re-run must never silently overwrite it — re-running kycnote on a client the pipeline has already been corrected for is exactly how a prior correction gets reverted without anyone noticing (see the Lange case, 2026-09-01/02: the same income-parsing and missing-investment-loan corrections were made by hand, then silently reverted by the next automated run).

When a validated note exists:
1. Synthesise the fresh content JSON as normal (Steps 1-4 below), from the current transcript/Fact Finder/conversation notes.
2. **Do not save it over the existing file.** Instead, diff the fresh synthesis against the existing note's content, paragraph by paragraph, and write the diff to `[client_folder]/Brightly/KYC_diff_<YYYYMMDD>.md` (create `Brightly/` if it doesn't exist) — every place the fresh version disagrees with the validated one, quoting both.
3. Tell the user a validated note already exists, name the diff file, and let them decide whether anything in the fresh synthesis should be manually folded in — never apply it automatically.

A KYC note with **no** recorded corrections (a first-ever run, or one that was never hand-corrected) is not "validated" in this sense — the normal Step 5 save-and-overwrite behaviour applies to it.

### Call recording / transcript

Aircall auto-generates a transcript for every call and syncs it into the client's
folder as a `.txt` file named `call_{direction}_{phone}_{YYYY-MM-DD}_{HH-MM}.txt`
(e.g. `call_outbound_0000000000_2026-06-11_15-15.txt`), alongside the matching
audio recording (same name, `.mp3`/`.m4a`/`.mp4`). **A transcript, when one
exists for a call, is always used in preference to transcribing the recording
— Whisper is a fallback for a call that doesn't have one yet, never the
default.** Step 1 makes this priority-per-call, not all-or-nothing: some calls
may have a synced transcript already and others not (Aircall sync lag, an
older recording predating the Aircall integration, a call recorded some other
way) — resolve each call independently.

**Search the root of the client's SharePoint folder** for both `call_*.txt`
transcripts and audio files (mp3, m4a, mp4) directly. Also check for a
`Recordings/` subfolder if one exists. List everything found with dates and
sizes.

**Pair each transcript with its matching recording by filename** — same
`{direction}_{phone}_{YYYY-MM-DD}_{HH-MM}` stem, different extension. For each
distinct call:
- transcript found (with or without a matching recording) → **use the
  transcript**, ignore the recording entirely; it's redundant once a
  transcript exists.
- recording found with no matching transcript → **fall back to
  Whisper-transcribing it** (Step 1).
- Some recordings won't match the `call_*` naming convention at all (older
  files, e.g. `Recording (3).m4a`) — these have no possible transcript pairing;
  treat them as recording-only.

**If nothing is found in the client folder** (neither transcripts nor
recordings), fall back to the shared Recordings folder:
`~/Library/CloudStorage/OneDrive-brightday/Recordings/`. List the 5 most
recent files there (transcripts and recordings both) and ask the user which
belong to this client.

There may be more than one call — for example, an initial discovery call
followed by a full KYC call. The user can name one or several.

**If the most recent call (transcript or recording) is from today**, offer to
use it automatically.

**If nothing is found anywhere yet** (e.g. OneDrive/Aircall hasn't synced),
tell the user and ask them to confirm the call is uploaded — do not ask which
call from an unrelated client's folder.

Note the selected calls in order (oldest first), each resolved to either its
transcript path or its recording path per the pairing rule above — Step 1
processes each independently and labels them separately before synthesis.

### Conversation notes file

After locating the client folder, check whether a file named **"[Client Full Name] Conversation Notes"** (or a close variant such as "[Surname] Conversation Notes", "[First Name] Conversation Notes", or with a `.docx` / `.txt` / `.pdf` extension) exists anywhere inside the client's SharePoint folder or its subfolders.

- If found, read its full contents and store it as `conversation_notes`. This file may contain pre-call notes, prior meeting summaries, follow-up items, important context, or specific adviser notes — **and critically, it may contain a product recommendation. This is the first source of truth for product selection (see Business Context above).**
- If not found, set `conversation_notes = null` and continue — this is optional context only.

⚠️ Do **not** treat the conversation notes file as a substitute for the call recording transcript. It is supplementary context — use it to cross-reference, fill gaps, and resolve ambiguities, not to replace what was actually said on the call.

---

## Step 0.5 — Join the shared run queue

Before any of the real work below (transcription, doc building — the parts that
spawn LibreOffice/Word or write into the OneDrive-synced tree), join the
cross-skill queue so this run doesn't collide with a concurrent inscalc/
newsoatool/soatool/client-fee-comparison run on the same machine:

```bash
python3 ~/.openclaw/workspace/shared/skill_queue.py --begin kycnote
```

This blocks until it's this run's turn, printing an immediate "Brightly is
starting on this now" or a queue position + rough ETA — relay that line to the
user as-is, the same way any other progress line is relayed. Keep the printed
`TOKEN: ...` value — Step 5.5 needs it to release the slot.

⚠️ **Release the slot before Step 6 (auto-run inscalc), not after.** inscalc
joins this same queue itself — if kycnote is still holding its slot when it
hands off to inscalc, inscalc's own `--begin` blocks forever waiting for a slot
kycnote won't free until inscalc finishes. See Step 5.5.

---

## Step 1 — Build the combined call transcript (transcript-first, recording as fallback)

⚠️ **If a call has no Aircall transcript yet and must fall back to Whisper, never
use a model smaller than `small`** — including one-off re-checks, spot
verification, or re-transcribing a single segment outside this documented flow.
A live verification (2026-09-01) found the `tiny` model misheard a spoken
figure by one digit ("$189.99" vs the correct "$189.90") on the exact same
segment `small` got right — these are client financial figures, and a
faster/smaller model trades away the numeral accuracy that matters most here.
If you're ever asked to re-listen to or re-transcribe a call for any reason,
use `small` — never reach for `tiny`/`base` because the task feels quick or
informal. (This warning doesn't apply when a call's Aircall transcript is
used directly — Whisper never runs for that call at all.)

Build a JSON manifest of the calls resolved in Step 0, oldest-first, each as
`{"transcript": path_or_null, "recording": path_or_null}` per the pairing rule
above, then run:

```bash
TEMP_DIR="/tmp/kycnote_temp"
mkdir -p "$TEMP_DIR" && chmod 700 "$TEMP_DIR"   # not world-readable — holds client PII

# manifest.json: e.g.
# [{"transcript": "/path/call_..._09-00.txt", "recording": null},
#  {"transcript": null, "recording": "/path/call_..._11-00.mp3"}]
cat > "$TEMP_DIR/call_sources.json" <<'JSON'
<the resolved manifest from Step 0>
JSON

python3 ~/.openclaw/workspace/skills/kycnote/scripts/build_transcript.py \
    "$TEMP_DIR/call_sources.json" "$TEMP_DIR/transcript.txt"
```

For each call, this reads its Aircall transcript directly when one exists
(fast, no Whisper/ffmpeg — the file is just parsed and speaker-fragments
consolidated into turns); only a call with **no** transcript falls back to
Whisper (model `small`, loaded once and reused across every such call in the
same run, never per-file). Errors are FATAL and never hidden — a missing file,
an empty result, or a call with neither a transcript nor a recording all stop
the script with a clear reason on stderr and a non-zero exit. **Never proceed
past this step on a failed or empty transcript.** The synthesis step quotes
the client from the transcript; with no transcript there is nothing to quote,
and continuing would fabricate client statements into a compliance document.
If it fails, report the failure in Teams and stop — do not fall back to the
fact finder alone.

The transcripts will have imperfect names and garbled jargon (Aircall's less so
than Whisper's, but neither is perfect) — cross-reference against the fact
finder **and the conversation notes file (if found)** to correct errors,
clarify names, and resolve ambiguous figures. Where the conversation notes
contain specific facts (e.g. a fund balance confirmed in a prior meeting, a
goal mentioned before the call), treat those as corroborating context — prefer
the transcript if there is a conflict, unless the conversation notes are
clearly more recent or specific. Where multiple calls exist, earlier calls
typically cover discovery/goals and the later call covers risk profiling and
product discussion.

---

## Step 2 — Extract fact finder data

```bash
python3 ~/.openclaw/workspace/skills/kycnote/scripts/extract_fact_finder.py "<path_to_xlsx>"
```

This reads **all relevant sheets** — Type Here, Fact Finder, and Risk Profile — and outputs a JSON summary containing:

- **Identity & employment**: name, DOB, address, employer, income, SGC, occupation, education/certs, manual labour flag
- **Super funds**: balance, investment option, insurance amounts, waiting/benefit periods, premiums, nomination type — for up to 5 funds
- **Other assets & liabilities**: property, other assets (car, boat, etc.) with values, liquid savings, debts
- **Family**: marital status, spouse details, dependants with ages, beneficiaries with names, relationships and share percentages
- **Health & insurance**: smoking, height/weight, significant health issues, pending tests, active or prior claims, external life/IP cover
- **Qualitative / open-ended fields** (these are the ones most commonly missed):
  - `what_got_you_thinking` — "What got you thinking about your Super?" (Fact Finder sheet)
  - `super_priorities` — "What are you wanting to prioritise?" (Fact Finder sheet)
  - `goal_retirement_vision` — ideal retirement description
  - `retirement_plan_if_short` — what they'd do if they fall short
  - `investing_preferences` — how much they want to be involved
  - `investment_freedom` — interest in broader asset types
  - `additional_comments` — free-text adviser notes (often includes residency, citizenship, job tasks)
- **Meta**: KYC adviser, fact find completed by, date

If the script fails (different Excel format), fall back: unzip the .xlsx, parse `xl/worksheets/sheet1.xml`, look for Field/Information column pairs. That fallback is for a file that **exists but won't parse** — a different problem from the file not being reachable at all.

`extract_xlsx()` reads both text-cell encodings a real xlsx can use (shared-strings, the
form Excel itself writes, and inline strings, the form openpyxl-based tools write) and
normalises both package-relative and package-absolute relationship paths — a workbook
saved/re-saved by an openpyxl-based tool anywhere upstream reads identically to one
Excel wrote directly. (Before 2026-09-01 it understood shared-strings only and assumed
relative paths; either mismatch made every sheet come back completely empty, silently.)
See `tests/test_kycnote_xlsx_parser.py` for the regression test.

### If the Fact Finder genuinely cannot be read

This means: after the proper hydration path above (not a raw `cp`/`ls` probe) — the
script itself reports it can't get the file local (its own "cloud-only, sync pending"
warning), or a real directory listing of `Fact Finder\` shows no `.xlsx` at all, even
after the OneDrive deadlock retry.

**This is not a minor gap to note in passing — it is the single biggest blocker this
skill can hit, and it must be surfaced as such, not folded quietly into one bullet of
the Step 3 checklist.** The Fact Finder is the structured, verified source of truth
for every financial figure in this note (super balances, contribution amounts,
insurance sums, fees). The call transcript is a *conversation*, not a data source —
a client speaking a balance aloud is not the same as a written record, and figures
recalled/transcribed from speech (especially anything with cents-level precision) are
exactly the kind of thing a transcription/language model can plausibly-but-wrongly
reconstruct. **Never treat the transcript as a substitute source of truth for
financial figures without saying so explicitly, at both the pre-flight stage AND in
the final output** — see Step 3 and Step 5.

---

## Step 3 — Pre-flight validation

Before generating anything, review the extracted fact finder JSON and transcript against the checklist below. Post a single clear summary message in Teams, then **wait for the user's reply** before proceeding to Step 4.

**For every flagged item, state both what looks wrong AND the suggested fix** — not just "please confirm". The point is to catch the paraplanner's data-entry and scoping errors *before* they flow into the KYC note, the needs analysis and the SOA, and to hand them a concrete next step (e.g. "occupation looks understated — confirm the full occupation for underwriting"), so the source is corrected once, upstream.

### Check this FIRST — is the Fact Finder itself accessible at all?

Before the field-level table below, check whether the Fact Finder loaded **at all**
(see Step 2's "If the Fact Finder genuinely cannot be read"). If it did not — this is
always 🔴 **Critical**, always the *first* line of the pre-check message, and it is
**never satisfied by a bare "proceed."** The paraplanner must explicitly acknowledge
that financial figures will come from the call only. Use this exact framing (not
folded into the ordinary critical bullet list):

> 🔴 **Fact Finder is inaccessible — every financial figure below (super balance,
> fees, insurance sums, contributions) is sourced from the call recording only, not
> a verified written record.** A spoken figure — especially anything stated to
> cents-level precision — may be mis-transcribed or misremembered. I can proceed on
> this basis, but every such figure will be marked unverified in the note, and I need
> you to explicitly confirm you want me to proceed without the Fact Finder rather
> than wait for it to sync. Reply "proceed without fact finder" to continue, or hold
> off and re-run once it's accessible.

Do **not** accept a bare "proceed" as satisfying this specific gate — the paraplanner
must have clearly meant *this*, not just the ordinary field-level items below (which
may also be present in the same message). If they reply with something ambiguous,
ask directly: "Just to confirm — proceed without the Fact Finder, using call-only
figures?"

If this gate applies, every financial figure sourced from the transcript must be
marked in the synthesised content (Step 4) and the final Word document itself — not
just mentioned in this pre-check message — see Step 4 and Step 5.

### What to check

**🔴 Critical — do not proceed until resolved**

| Check | Flag if… |
|---|---|
| Full name | First name or last name is missing |
| Date of birth | Missing or parses to a clearly wrong date (future, or implausibly old) |
| Super fund | No fund found, or a fund has no balance recorded |
| Gross income | Blank or zero (needed for insurance calculations) |
| Significant health issues | Field is blank entirely (not "No" — genuinely unanswered) |
| Active insurance claim | Field is blank (if insurance is in scope, this must be answered) |

**🟡 Important — flag and seek clarification; proceed only once user confirms**

| Check | Flag if… |
|---|---|
| "What got you thinking about your Super?" | Blank — key motivator for the goals narrative |
| "What are you wanting to prioritise?" | Blank — affects how super and investment goals are framed |
| Beneficiary detail | Name filled but relationship missing, or vice versa |
| Binding nomination | Shows as "Non-binding" — flag so adviser is aware going into the note |
| IP cover — wait/benefit period | Income protection recorded but wait period or benefit period is missing |
| Will | No will recorded — confirm this is accurate, not an oversight |
| Retirement vision | Blank in fact finder — confirm it was covered on the call |
| Fact find completion | `fact_find_completed_by` is blank — who completed it? |
| **Cell format / shift (data quality)** | A Yes/No field (smoker, manual-labour flag, active claim) holds free text, or occupation reads like a sentence rather than a job title — the fact-finder cells look shifted/mis-keyed. **Suggest:** confirm the correct smoker status and full occupation before they flow into the note and the insurance quote. |
| **Stale value** | A cell carries an update note/comment, or the transcript gives a different current figure (address, income, salary sacrifice) than the fact-finder cell. **Suggest:** confirm the current value — it flows to the note, the SOA and the consent/authority forms. |
| **Omni Life occupation match** | The match is not exact/unambiguous, needs a variant the fact finder doesn't settle (qualified? heights? underground?), or hits an underwriting-sensitive marker — see "Omni Life occupation match" below. (A clean, exact, marker-free match is not a flag: just state it in the pre-check or ✅ message.) Show the fact-finder occupation → best-fit Omni Life title, plus any underwriting-sensitive marker. **Suggest:** the matched title; the paraplanner confirms it or gives the right one. |
| **Underwriting factors (insurance in scope)** | Client is a smoker/vaper, has an obese BMI, a recorded pre-existing condition, or a hazardous/manual occupation. **Suggest:** treat the premium as indicative / pre-underwriting, disclose these factors, and obtain a **rated** (not standard-risk) quote — a loading or exclusion (often on the most likely claim) is likely. |
| **Beneficiary eligibility (SIS)** | The intended super beneficiary is not an obvious SIS dependant — parents, a sibling, an adult financially-independent child, or an unconfirmed de-facto partner. **Suggest:** confirm eligibility (cohabitation on a genuine domestic basis for a de-facto) or route the benefit via the estate / LPR + will — a direct binding nomination to a non-dependant is invalid. |

**🟢 Minor — note only; proceed unless the user raises it**

| Check | Flag if… |
|---|---|
| Retirement plan if short | Blank — will draw from transcript if available |
| Investing preferences / freedom | Both blank — will draw from transcript |
| SGC rate | Not 12% — confirm this is correct for the employer |
| Salary sacrifice | Shows "Conversation around this" or similar non-numeric — confirm intent |

### Omni Life occupation match

The client's occupation determines whether they can get insurance, how it is rated, and
what the quote and application say — so map it to Omni Life's own occupation list on
every run, using:

`~/.openclaw/workspace/skills/kycnote/references/omni-life-occupation.md`

Read the file's "How to match" section and follow it. In short:

- Match on **what the client actually does** — the fact-finder occupation, plus job
  tasks from the call, `additional_comments` and the manual-labour flag — not just the
  employer's job title. "Site supervisor" who is on the tools daily is not
  "Building industry, supervisor" without checking.
- Pick the **most specific variant** that is true (qualified / apprentice year, over or
  under 10m, field vs office, underground / offshore, working from home, long distance,
  owner/manager vs hands-on). The variant is usually what changes the rating.
- Use **only titles that appear on the list**. If nothing fits, use the closest Generic
  category and say so. If two titles fit, give both and what decides between them.
- Flag any **underwriting-sensitive marker** listed in the reference file.
- **Do not state an occupation class or say the client can/can't get cover.** The list
  has no class ratings yet — insurability is for Omni Life underwriting to confirm.

Every pre-check message (or ✅ message) states the matched Omni Life title. It becomes a
numbered 🟡 item only when there's something to decide — not exact, variant unclear, or
an underwriting marker. Pre-check line format for that case:

```
2. Occupation: fact finder says "Sparky — mine site, FIFO" → best Omni Life match:
   "Mining — electrician" (alt: "Electrician" if not on a mine site).
   ⚠ Underwriting: mining role — confirm surface vs underground with Omni Life.
   → Suggested fix: use "Mining — electrician"
```

The paraplanner's confirmed (or corrected) title is the one used everywhere downstream
(Step 4) — never the raw fact-finder text.

### Message format

Post this in Teams before proceeding (omit any severity block if it has no items).
**Number the items** and give each one a **suggested fix**, so the paraplanner can
**confirm it or offer an alternative** item-by-item:

```
📋 KYC Pre-check — [Client Full Name]

I've reviewed the fact finder and found the following before generating the note.
For each, I've suggested a fix — reply "confirm 1, 3" to apply my suggestion, give me
the correct value to use instead, or say an item is fine as-is:

🔴 Critical — I can't proceed until these are confirmed or corrected:
1. [what looks wrong] → Suggested fix: [the fix]

🟡 Important — please confirm or correct:
2. [what looks wrong] → Suggested fix: [the fix]

🟢 Minor — I'll apply my suggestion unless you say otherwise:
3. [what looks wrong] → Suggested fix: [the fix]

Reply e.g. "confirm 1 & 3; for 2 the occupation is Boilermaker" — or "proceed" to
generate as-is.
```

Each line is a **confirm-or-alternative** decision: the paraplanner confirms the
suggested fix (apply it exactly), gives a different value (apply that instead), or
tells you it's fine (leave the fact-finder value).

If there are **no issues at all**, post a brief confirmation instead:
```
✅ Fact finder looks complete for [Client Full Name] — proceeding to generate the KYC note.
Omni Life occupation: [matched title]
```
and continue immediately without waiting.

**Do not generate any part of the KYC note until the user replies "proceed" (or equivalent) or there are no issues.**

---

## Step 3.5 — Apply the paraplanner's resolutions

When the paraplanner replies to the pre-flight with anything other than a bare
"proceed", treat every instruction in that reply as a **resolution to apply before
synthesis**. This is the whole point of the pre-flight: the paraplanner fixes the data
here, in one short instruction, and Brightly carries the fix through into the note —
they should never have to edit the generated document afterwards.

Read the reply against the flags you raised, apply each instruction to the working
data, and **do not re-flag or re-ask a point the paraplanner has already resolved.**
Instructions often arrive together with "proceed" (e.g. "make the above changes then
proceed") — apply them and continue; do not wait for a second confirmation.

**Defaults by severity when the paraplanner replies "proceed" without addressing an
item:** a 🟢 **Minor** item — apply your suggested fix (the pre-flight said you would
unless told otherwise). A 🔴 **Critical** or 🟡 **Important** item — do **not** silently
apply your suggestion; a Critical item is unresolved (do not proceed until it is), and
an Important item is left as the raw fact-finder value with a brief note that it was
raised and not confirmed. Never apply a suggestion the paraplanner declined.

### Classify and apply each instruction

| Type | Looks like | How to apply |
|---|---|---|
| **Confirm the suggested fix** | "confirm 1 and 3", "yes apply that", "1 is right" | Apply the **exact fix you suggested** for that numbered item (the value or action from your pre-flight message) — no need to re-ask. |
| **Offer an alternative** | "for 2 the occupation is Boilermaker", "smoker = No, not the lifting text", "address is 3/8 Bayview Tce" | Apply the paraplanner's value **instead of** your suggestion — it overrides both the raw fact-finder value and the fix you proposed. |
| **Data correction / confirmation** | "health = managed and stable", "manual labour no", "SGC is 11%" | Override the extracted fact-finder value with the corrected one for the rest of the run. The corrected value — not the raw FF value — flows into both the data and every narrative that depends on it. |
| **Add a note** | "make a note in the insurances section about the BMI" | Include that content in the named section (the relevant goals narrative **and** the paraplanning field), phrased professionally, drawn from the detail you flagged. |
| **Disregard / exclude** | "disregard the second $100k insurance figure" | Exclude it from the note entirely — do not mention it anywhere. |
| **Scope / product confirmation** | "Pearl X High Conviction, High Growth risk profile, Life + TPD only (no IP, no Trauma)" | Set the paraplanning fields (`model`, `risk_profile`, insurance scope) accordingly; ensure any excluded cover (IP, Trauma) is explicitly stated as out of scope in both the paraplanning insurance field and the insurance goals narrative. |

Worked example (the arthritis / BMI / dual-insurance case):

- "update [significant health issues] to managed and stable" → set the health status to
  "Arthritis — managed and stable" (not "No") and write the health/insurance narrative
  from that corrected fact.
- "yes make a note in the insurances section [about BMI]" → add an explicit note in the
  insurance narrative and paraplanning insurance field that BMI is ~43 and may affect
  underwriting (loading/exclusion), for adviser awareness.
- "disregard the second $100k insurance figure" → drop it; report only the Fund 1
  Life/TPD figures.
- "manual labour no" → keep manual labour recorded as No.
- "Pearl X High Conviction, High Growth, Life + TPD only (no IP, no Trauma)" → set model,
  risk profile, and scope IP + Trauma explicitly out.

### Record every applied resolution

Document each change in `section1.paraplanning.further_notes` so the adviser can see
what was altered and why — for example:

> "Per adviser instruction (26/08/2026): significant health issues updated from 'No' to
> 'Arthritis — managed and stable'; BMI (~43) noted in the insurance section for
> underwriting awareness; second $100k insurance figure disregarded (Fund 1 cover only);
> manual labour confirmed as No."

**An override that changes an underwriting-relevant or advice-relevant fact must always
be visible in the note — never silent.**

### If an instruction is ambiguous

Apply the most reasonable reading and note the assumption in `further_notes`. Only
re-ask in Teams if applying the wrong reading would **materially** change the advice
(e.g. a scope or product ambiguity). For everything else, proceed — a second round of
questions defeats the "one simple instruction" goal.

Then continue to Step 4 using the **resolved** data (extracted fact finder + the
corrections applied above).

---

## Step 4 — Synthesise the content JSON

Using transcript + the **resolved** fact finder data (Step 3.5 corrections applied) + conversation notes (if available), synthesise a content JSON file with this structure.

**If the Fact Finder was inaccessible and the paraplanner explicitly approved
proceeding (Step 3's gate)**, every financial figure sourced only from the transcript
must carry a visible marker **in the note itself**, not just in the earlier Teams
message — e.g. in `section1.paraplanning.further_notes`: *"⚠ Fact Finder was
inaccessible for this call — the following figures are as stated on the call only,
not verified against a written record: QSuper balance $89,162.33, salary sacrifice
$189.90/fortnight. Confirm against the Fact Finder once it syncs before relying on
these for the SOA."* Also add the same caveat inline next to each such figure in
Section 2's prose (e.g. "a current QSuper balance of approximately $89,162.33 *(as
stated on the call, unverified — TBC against Fact Finder)*"). This must also carry
through to Step 5's completion message — never let an unverified figure read as
plain fact anywhere downstream.

If `conversation_notes` was found, incorporate it as follows:
- **Product selection first**: check the conversation notes for any product recommendation before applying the fallback logic (see Business Context above).
- **Fill gaps**: if the transcript is unclear or incomplete on a topic (goals, insurance preferences, estate planning wishes), check the conversation notes for clarifying detail.
- **Enrich narratives**: adviser observations or context noted before the call can be woven naturally into Section 2 prose (e.g. "Prior to the call, Tom had noted that...").
- **Do not invent**: only include information that is actually present in the transcript, fact finder, or conversation notes — do not extrapolate beyond what is documented.
- **Flag discrepancies**: if the conversation notes contradict the transcript (e.g. a different fund balance), note this in `section1.paraplanning.further_notes` for the paraplanner to resolve.

**Before writing any prose**, determine the client's gender from the fact finder title (Mr → he/his/him; Mrs/Ms/Miss → she/her/hers) or from pronoun cues in the transcript. Apply it consistently in Section 2. Section 1 goals narratives use "you/your" — see Voice guidance below.

**Goals narratives must be driven by the transcript, not the template.** For each goal category, first find what the client actually said about that topic — their specific situation, their stated motivation, their own words. Write the narrative from that material outward. The category headings (super, insurance, etc.) are just filing labels; the content must be uniquely theirs. A goals section that could belong to any client has not been written correctly.

**If there are multiple call transcripts**, synthesise across all of them — the final KYC note represents the complete picture from every call, not just the most recent one. Where content differs between calls (e.g. a goal was refined or a figure updated), use the most recent version. The Section 2 file note should reflect the chronology naturally: "During the initial call on [date], Tom discussed... In the follow-up call on [date], Tom confirmed..."

```json
{
  "meta": { "client_full_name": "..." },
  "section1": {
    "paraplanning": {
      "platform": "DASH",
      "risk_profile": "...",
      "model": "Pearl Plus | Pearl X | Pearl Lite — select based on product selection logic in Business Context (conversation notes first, then adviser instruction, then fallback logic)",
      "insurance": "... — must explicitly state whether Trauma Insurance is scoped in or out, AND end with the confirmed Omni Life occupation (+ any underwriting marker). E.g.: 'In line with insurance SOP. Trauma insurance: include quote for client review. Omni Life occupation: Mining — electrician (surface; confirm with underwriting).' or 'Trauma insurance: not discussed / not in scope for this engagement. Omni Life occupation: Accountant (qualified).'",
      "further_notes": "..."
    },
    "goals": {
      "super": { "scope": "In Scope", "narrative": ["Bullet 1 with fact and quote...", "Bullet 2...", "Bullet 3..."] },
      "insurance": { "scope": "In Scope", "narrative": ["Bullet 1 — current cover + quote...", "Bullet 2 — scope of engagement + trauma in/out...", "Bullet 3..."] },
      "contributions": { "scope": "Not in Scope — not discussed: [ADVISER — explain why contributions were not discussed]", "narrative": ["Contributions were not discussed during your consultation as [ADVISER — reason], and have therefore not been included in this advice."] },
      "estate_planning": { "scope": "Scoped in — limited to superannuation beneficiary nominations and will", "narrative": ["Bullet 1 — current nomination per fund (type, beneficiaries, %)...", "Bullet 2 — goal: binding non-lapsing nomination...", "Bullet 3 — will status + advice to obtain / review and update it...", "Bullet 4 — EPOA status if known..."] },
      "retirement": { "narrative": ["Bullet 1 — target age + years to go...", "Bullet 2 — retirement vision quote...", "Bullet 3 — fallback plan or other assets..."] }
    },
    "risk_profile_note": "Note about call context if needed...",
    "risk_profile": {
      "_IMPORTANT": "⚠️ q1-q6 = client's answer ONLY. The question text is printed by build_kyc.py automatically. Do NOT include the question in these fields or it will appear twice.",
      "q1": "[ONLY the client's spoken response from the transcript — do NOT repeat the question text here]",
      "q2": "[ONLY the client's spoken response from the transcript — do NOT repeat the question text here]",
      "q3": "[ONLY the client's spoken response from the transcript — do NOT repeat the question text here]",
      "q4": "[ONLY the client's spoken response from the transcript — do NOT repeat the question text here]",
      "q5": "[ONLY the client's spoken response from the transcript — do NOT repeat the question text here]",
      "q6": "[ONLY the client's spoken response from the transcript — do NOT repeat the question text here]",
      "recommendation": "[Risk profile from conversation notes]"
    }
  },
  "section2": {
    "header": {
      "client": "Full Name",
      "adviser": "Thomas Strmecki",
      "date": "dd Month yyyy",
      "method": "Telephone",
      "purpose": "Initial KYC consultation",
      "kyc_researcher": "KYC research conducted by provisional adviser Patrick Gray under the supervision of Scott Brouwer."
    },
    "scope_discussion": "...",
    "general_discussion": "...",
    "client_goals": "...",
    "personal_insurance": "...",
    "risk_profile_discussion": "...",
    "recommended_risk_profile": "...",
    "super_product_discussion": "...",
    "estate_planning_discussion": "...",
    "advice_fees": "..."
  }
}
```

Write this to `/tmp/kycnote_temp/[client]_content.json`.

**Optional fields (all default to the standard wording, so leave them out normally):**
`section1.risk_profile.client_confirmed` (default "Yes"), `section1.risk_profile.recommendation_label`
(default "Tom's final recommendation"), and `section2.header.prepared_by` (default "Thomas Strmecki").
Set them only when the record does not support the default, e.g. the risk questionnaire was not
completed on the call (`"client_confirmed": "Not confirmed. The questionnaire was not completed on the
recorded calls."`). For **holistic clients** also add `section1.holistic` and
`section2.holistic_discussion`; see "Holistic clients" below.

---

## Step 5 — Build the Word document

```bash
content_json="/tmp/kycnote_temp/[client]_content.json"
# output_docx is the client's OneDrive path resolved in Step 0
python3 ~/.openclaw/workspace/skills/kycnote/scripts/build_kyc.py "$content_json" "$output_docx"
```

Tell the user: "Done — [Client Full Name] KYC File Note saved to their SharePoint folder."

**If Step 3's Fact-Finder-inaccessible gate applied**, this completion message must
repeat the caveat prominently — it is not enough that it was said once in the earlier
pre-check. Append, e.g.: *"⚠ The Fact Finder was inaccessible for this run — every
financial figure above (super balance, contributions, insurance sums) came from the
call recording only and is marked unverified in the note. Please confirm these
against the Fact Finder once it syncs before this feeds into an SOA."* Never let the
completion summary state these figures as plain, unqualified fact.

---

## Step 5.5 — Log the run

Every skill run is recorded in the client's shared changelog — one continuous,
timestamped audit trail per client, in `[ClientFolder]/Brightly/changelog.json`, that
`soa-compliance-check` reads later as context and every other skill in the pipeline
appends to. Write one entry for this run, covering every pre-flight item raised in
Step 3 and how it was resolved in Step 3.5.

Write a JSON file, e.g. `/tmp/kycnote_temp/[client]_changelog_entry.json`:

```json
{
  "skill": "kycnote",
  "trigger": "run kycnote on [Client Full Name]",
  "status": "completed",
  "outputs": ["[output_docx path]"],
  "flags": [
    {
      "severity": "critical",
      "field": "significant_health_issues",
      "issue": "Field ticked No but notes mention arthritis (4-year history)",
      "resolution": "applied",
      "resolution_detail": "Updated to 'Arthritis — managed and stable' per adviser instruction",
      "resolved_by": "paraplanner_instruction"
    }
  ]
}
```

Map each Step 3 pre-flight item to a `flags` entry: 🔴 Critical → `"severity": "critical"`,
🟡 Important → `"severity": "material"`, 🟢 Minor → `"severity": "minor"`. Map its outcome
to `resolution`: an instruction applied in Step 3.5 → `"applied"` with `resolved_by:
"paraplanner_instruction"`; something Brightly resolved itself from the transcript/FF
without being asked → `"applied"` with `resolved_by: "auto"`; a 🟢 Minor item nobody
commented on (proceeded automatically) → `"applied"`, `resolved_by: "auto"`; anything
genuinely left open → `"unresolved"`. If Step 3 found no issues at all, `flags` is `[]`.

**If the Fact-Finder-inaccessible gate applied**, it is always its own flag —
`"severity": "critical"`, `"field": "fact_finder_accessibility"`, `"issue"`: which
figures were transcript-only (name them, e.g. "QSuper balance, salary sacrifice
amount — no Fact Finder available"). Its `resolution` is `"applied"` with
`resolved_by: "paraplanner_instruction"` **only if** the paraplanner explicitly said
"proceed without fact finder" (not a bare "proceed") — otherwise it's `"deferred"`
with `resolved_by: "unresolved"`, since the figures are still genuinely unverified
regardless of how the run was allowed to continue. This flag should make an unverified
KYC note visible to `soa-compliance-check` later even if everyone forgets to mention
it by then.

Then append it:

```bash
python3 ~/.openclaw/workspace/skills/kycnote/scripts/changelog.py append \
  --client-folder "<client_folder_root>" \
  --entry "/tmp/kycnote_temp/[client]_changelog_entry.json"
```

**Log the run even if this skill failed.** Build and append the entry from a point
that always executes, setting `status`: `completed` on success, `failed` if the KYC
note could not be produced (name the reason in `notes`), `stopped` if the user
aborted. An unlogged failed run is the one thing the audit dashboard cannot see.
This runs silently (no need to mention it to the user) unless it errors — a changelog
write failure should never block the KYC note being reported as done.

**Release the run-queue slot from Step 0.5 now, before Step 6.** Always release it
here — success, failure, or stopped — the same "runs no matter what" rule as the
changelog write above, for the same reason: an un-released slot wedges the queue
for every other skill on the machine, not just an un-logged run being invisible.

```bash
python3 ~/.openclaw/workspace/shared/skill_queue.py --end "<token from Step 0.5>"
```

---

## Step 6 — Auto-run inscalc

Once the KYC File Note has been successfully saved, **automatically run the inscalc skill** without waiting for the user to ask. Do not ask for permission — this is always done as part of the KYC workflow.

Pass the resolved file paths directly — no file discovery needed since they were already found in Step 0:

- **Fact Finder path**: already resolved in Step 0
- **KYC File Note path**: `$outputDocx` — the file just saved
- **Client name**: already known

Invoke inscalc exactly as if the user had said "run inscalc on [Client Full Name]", but skip inscalc's own Step 0 file discovery and pass the paths directly.

If inscalc completes successfully, append to the completion message:

> "Done — [Client Full Name] KYC File Note and Insurance Needs Calculator saved to their SharePoint folder."

If inscalc fails for any reason (e.g. missing FF fields, LibreOffice not available), report the KYC note as done and tell the user:

> "KYC File Note saved. Insurance Needs Calculator could not be completed automatically — run 'inscalc [Client Full Name]' to retry when ready."

---

## Document writing style

- **Section 1 goals narratives use bullet points** — see format guidance below. Every other section in both Section 1 and Section 2 is prose.
- **Be specific** — exact dollar amounts, exact fund names, exact insurance figures from the fact finder.
- **Firm name**: always "Brightday" (never "Bright Day" or "BrightDay").

### Voice — Section 1 Goals narratives

The Client Goals Summary narratives use **second person ("you/your")** — written as though summarising the client's own stated goals back to them. This mirrors the language used in Brightday's SOA goals section and reads naturally when cross-referenced by the client.

**Format: short bullet points, not prose paragraphs.** Each goals section (super, insurance, retirement) is a list of 3–6 concise bullets. Each bullet captures one specific point — a fact, a concern, a goal, or the client's own words. The narrative JSON field must be an **array of strings** (not a single string), so that `build_kyc.py` renders them as bullets.

**Quoting is mandatory, not optional.** Every goals section must contain at least 2–3 direct or partial quotes from the transcript, woven naturally into the bullets. Client quotes are the strongest signal that a goal has been genuinely understood rather than assumed. A short phrase in quotation marks is enough.

The quote should capture *why* the client wants something, not just *what* they want:
- ❌ "You would like to review your superannuation."
- ✅ "You mentioned you had 'just left it on autopilot' since your first job and had never reviewed whether the fund was right for you."

Both may be true — but only one is personal.

**What each category's bullets should cover:**

⚠️ **Current fund name and balance — verbatim from the Fact Finder, never inferred.** The
current super fund **name** and **balance** must be transcribed exactly from the Fact Finder
(the fund record / member number section) — never from a mis-heard transcript, never a
default or "common" fund name, never carried from a similar client. A wrong fund name seeds
a wrong rollover instruction downstream (soatool copies the KYC). If the transcript and the
Fact Finder disagree on the fund, use the **Fact Finder** and note the discrepancy in
`section1.paraplanning.further_notes`. If the Fact Finder has no fund/balance recorded, say
so explicitly — do not fill a plausible-looking name.

**Super bullets** — include:
- Current fund(s), balance, and investment option (exact figures from the fact finder)
- A quote capturing *why* they want to act now (motivation, trigger, what got them thinking)
- Their specific goal for the super (growth, consolidation, fees, involvement level)
- Any relevant circumstance (multiple funds, employer contributions, gap in engagement)
- Quote capturing their openness/preference around investment approach

**Insurance bullets** — include:
- Current cover: what they hold and where (fund name, cover amounts from the fact finder)
- A quote capturing their concern or motivation (family, income dependence, underinsurance awareness)
- What scope of insurance is being reviewed (IP, life, TPD, trauma — and whether trauma is in or out with reason)
- Any relevant health or claims context that affects underwriting

**Retirement goal bullets** — include:
- Target retirement age and approximate years to go
- A quote capturing their vision of retirement (lifestyle, income expectations, "what does good look like")
- What they would do if savings fall short (quote if available)
- Other assets or income sources feeding into retirement (property, spouse super, etc.)

**Example super section (array format):**
```json
"super": {
  "scope": "In Scope",
  "narrative": [
    "You currently hold $87,432 with Aware Super in the default Balanced option — the same fund since your first job.",
    "You mentioned you had 'just left it on autopilot' and had never reviewed whether the fund or investment option was right for you.",
    "You expressed interest in a more actively managed approach and said 'I want to actually know what's happening with my money.'",
    "Your goal is to maximise your balance over the next 15+ years and ensure you are in the right structure heading into retirement."
  ]
}
```

Identify the client's gender from the fact finder title (Mr → he/his/him; Mrs/Ms/Miss → she/her/hers) or from transcript cues — you will need this for Section 2.

### Voice — Section 2 File Note

The File Note is Tom's **meeting record** — it uses **third person with gendered pronouns**. Introduce the client by full name on the very first mention, then use he/she/his/her/him/her for all subsequent references. Never repeat the client's name in consecutive sentences when a pronoun reads naturally.

Example:
> "Emery Ellery attended an initial KYC consultation with Tom on 3 June 2026. He expressed a clear desire to maximise his superannuation balance over the long term. His employer contributes 11% SGC and he indicated he is comfortable with a high growth strategy."

- **Tom's perspective throughout**: "Tom discussed...", "Tom recommended...", "Tom explained..."
- **Include direct quotes** from the call where they add colour: e.g., "As he put it, 'I just left it and didn't touch it.'"
- **Only quote words the client actually said.** A phrase in quotation marks must be a real verbatim from the transcript/notes — never invent, paraphrase, or polish a quote. If you don't have the client's actual words, write it as plain narrative, not a quotation. (A fabricated "goal" quote is a downstream SOA finding.)
- **Full name on first reference**, then pronouns thereafter.
- **Section 1** is for the paraplanner — concise, instructional, the facts they need.
- **Section 2** is the meeting record — warm, detailed, tells the story of the conversation.
- If something wasn't discussed: say so honestly in the Section 2 meeting record. "Contributions were not discussed in this session." (Estate planning is the exception for **scope** — it is always scoped in even when the call didn't cover it; see "Estate planning narrative".)

### Scope precision — "not discussed" is not "declined"

A recurring **compliance defect** flows downstream when the KYC marks an area a bare
"Not in Scope": the SOA's Advice Limitations template then asserts the client actively
**declined** advice on it — a statement the file cannot support if the topic was never
raised. The KYC must make the distinction explicit so the advice reflects reality.

**Estate planning is never out of scope** — this section does not apply to it. Even
when it wasn't raised on the call, it stays scoped in (limited to super beneficiary
nominations and the will) — see "Estate planning narrative" below. Never write
"Not in Scope" / "not discussed" / "declined" in the estate planning scope.

For every out-of-scope area, record **which** of these it is, and **why**:

- **Not discussed** — never raised, or raised only as background. A bare "not
  discussed" is **not acceptable on its own**: leaving a relevant advice area
  uncovered with no reason is itself a compliance gap (why was it not covered?).
  So **do not just write "not discussed" — prompt the adviser to explain WHY it
  was not discussed** and capture that reason. Emit a red adviser-fill prompt:
  **`[ADVISER — explain why {area} was not discussed with the client, e.g. not
  relevant to this engagement / client has no {debts/dependants/personal
  investments} / client asked to focus only on {X} / to be covered at a later
  review]`**. Then the reason (not a bare "not discussed") is what flows into the
  scope field and narrative. Never write or imply the client declined it.
- **Insurance income replacement:** never write a number of years of income
  replacement (e.g. "0 years", "no income replacement") unless the adviser or
  client actually said it. inscalc applies the flat 5 years itself (for a single
  client with no dependants it puts the 5 years in TPD only and lifts Life to
  match). It reads a stated figure in the KYC as an override, so an inferred
  "0 years" wipes out the 5 years on both covers (Ethan Shaw, 2026-10-19). Record
  marital status and dependants as facts only.
- **Client declined** — the client actively considered the area and chose not to
  include it. Use only where the call actually supports it. Wording:
  *"You were offered a cash-flow and debt review and elected not to include it at
  this stage."*
- **Deferred / conditional** — out of scope for a stated reason (e.g. pending a claim,
  to be revisited). Wording: *"A full insurance review has been deferred until your
  workers-compensation claim resolves."*

Qualify the `scope` field accordingly — `"Not in Scope — not discussed: {reason}"`
(the adviser-supplied reason, never left blank), `"Not in Scope — client declined"`,
or `"Not in Scope — deferred (reason)"` — rather than a bare `"Not in Scope"`, and
write the narrative in the matching language above, stating the reason:
*"Contributions were not discussed during your consultation as {reason}, and have
therefore not been included in this advice."* This lets soatool generate accurate
Advice Limitations wording; it must **never** convert "not discussed" into an active
decline.

**If in doubt, treat it as "not discussed" AND prompt the adviser for the reason** —
that is the truthful, defensible record. Never leave the reason blank, and only
record a decline when the call clearly shows one.

### Insurance narrative

The insurance goals narrative and the paraplanning request insurance field must **both** explicitly state whether Trauma Insurance has been scoped in or out of this engagement. This must be drawn from what was discussed in the call — do not assume.

**If Trauma is scoped in**, include it in the paraplanning request insurance field and note it in the insurance goals narrative:

- Paraplanning request example: "In line with insurance SOP. Income protection: 30-day waiting period. Trauma insurance: include quote for client review."
- Insurance goals narrative example (second person, array format):
  ```json
  "narrative": [
    "You currently hold default group cover within AustralianSuper — Life: $320,000, TPD: $320,000, IP: $4,200/month.",
    "You said 'I've got two kids and a mortgage — if something happened to me I'd want them looked after' — your cover review is driven by this concern.",
    "Income protection and trauma insurance have been scoped in for this engagement, with quotes to be presented in the Statement of Advice.",
    "You would prefer insurance funded through superannuation where possible."
  ]
  ```

**If Trauma is not scoped in**, this must still be stated explicitly — both in the paraplanning request and the insurance goals narrative — with the reason drawn from the call:

- Paraplanning request example: "In line with insurance SOP. Income protection: 90-day waiting period. Trauma insurance: not in scope for this engagement — client declined at this stage."
- Insurance goals narrative example (second person, array format):
  ```json
  "narrative": [
    "You currently hold default group cover within Aware Super.",
    "Insurance was discussed during the consultation, however you are currently on a workers compensation claim and new underwritten cover cannot be written while the claim is active.",
    "Trauma insurance is not in scope for this engagement — your existing group cover will be retained and a full insurance review deferred until the claim is resolved."
  ]
  ```

### Occupation in the insurance sections

Use the **confirmed Omni Life occupation** from Step 3 (never the raw fact-finder text):

- **Paraplanning request insurance field** — always end with `Omni Life occupation: <title>`,
  plus any underwriting marker in brackets. Include it even when insurance is out of
  scope, so a later insurance review starts from the right title.
- **Section 2 `personal_insurance`** — when insurance was discussed, state the client's
  occupation and the Omni Life title it maps to in one sentence, and record any
  underwriting-sensitive aspect of the role factually (e.g. "Tom noted that his role
  involves regular work at heights above 10 metres, which may affect how Omni Life
  underwrites his cover."). Do not state a class, a loading, or that cover will be
  declined — say it is subject to underwriting.

### Estate planning narrative

Estate planning is **always scoped in** — for every client, whether or not it came up
on the call — **limited to two things: superannuation beneficiary nominations, and
advice to get (or review and update) a will.** The scope label is always exactly:
**"Estate Planning Goals — Scoped in — limited to superannuation beneficiary nominations and will"**
(`build_kyc.py` enforces this label; newsoatool reads "scoped in" as in scope).

Never write "Not in Scope", "not discussed" or "declined" for estate planning, and never
emit an `[ADVISER — explain why estate planning was not discussed]` prompt. If the call
didn't cover it, build the narrative from the fact finder (will status, nomination type,
beneficiaries and shares per fund) — and don't invent client quotes about it.

The narrative must cover, as bullets:
1. **Current nominations** — for each super fund: nomination type (binding / non-binding /
   lapsing / none), who the beneficiaries are and their shares.
2. **Nomination goal** — establish or confirm a **binding non-lapsing beneficiary
   nomination** on the super being advised on, so the benefit goes where the client
   intends. Flag a non-binding nomination as one the trustee isn't bound to follow.
3. **Will** — current status, then the advice:
   - **No will** → recommend the client obtains a will from a solicitor / estate planning
     specialist, so assets outside super (and super paid to the estate) go where they intend.
   - **Has a will** → recommend they review it, and update it if it's out of date or
     doesn't line up with their super nominations or current circumstances.
   - **Drafted but not signed** → recommend they finalise and sign it.
4. **EPOA / medical authority** — state the status as a fact if known; don't add advice
   beyond the will.

Brightday doesn't draft wills — the advice is to see a solicitor; don't promise an outcome.

**Wishes beyond nominations and the will (holistic clients).** When the client wants more
than that (a trust to hold or split assets for the children, a testamentary trust, succession
for their trusts or companies) and "Wider estate planning" is not in scope, don't advise on
it and don't drop it. Record it neutrally in the narrative as the client said it, and list
the client's own words in `section1.goals.estate_planning.scope_flags` (a list of strings).
For a holistic note the builder then adds an **"Adviser Scope Check — Estate Planning Beyond
Nominations"** section (shared/estate_scope.py, vendored here): the quotes, plus any it finds
itself (wishes, and circumstances like trusts or companies the client controls), the decision
for the adviser (widen the scope, refer to a solicitor, or record it as out of scope) and
what to gather if widened. It prints `FLAG:` when it does. Raise it in the Step 3 pre-check
too. The heading avoids "Goals" so newsoatool doesn't read it as the estate goal.

Section 2's `estate_planning_discussion` stays a truthful meeting record: if estate
planning wasn't discussed on the call, it may say so, but then note that it has been
scoped in (limited to beneficiary nominations and the will) per Brightday's standard
approach.

**Examples (second person, array format):**

Always scoped in. Discussed on the call — will drafted but not signed:

```json
"narrative": [
  "You currently have a binding nomination with AustralianSuper in favour of your husband James (100%), with your parents as contingent beneficiaries.",
  "Your goal is to establish a binding non-lapsing beneficiary nomination on your superannuation so it is paid to James as you intend.",
  "You and James have attended your solicitor to prepare a will, enduring power of attorney, and medical authority — however the documents have not yet been signed. You said 'we keep meaning to get it done'.",
  "We recommend you finalise and sign your will with your solicitor, so it works together with your super nomination."
]
```

Not discussed on the call (built from the fact finder — no quotes) — no will, non-binding nomination:

```json
"narrative": [
  "You have a non-binding nomination with Rest in favour of your sons, Daniel and Lucas, at 50% each. A non-binding nomination guides the trustee but does not bind it.",
  "Your goal is to put a binding non-lapsing beneficiary nomination in place on your superannuation so it is paid to your sons as you intend.",
  "You do not currently have a will. We recommend you obtain one from a solicitor or estate planning specialist, so your assets outside super — and any super paid to your estate — are distributed as you wish."
]
```

## Holistic clients (extension)

Most clients buy super and insurance advice only, and their note is exactly as described above.
**Holistic clients** have also bought advice on other modules (from the Scope Price Check tool).
For them, add the holistic sections; for everyone else, leave them out and nothing changes.

**When it applies.** Any one of these:
- a saved Scope Price Check PDF in the client's `Scope/` folder listing a module other than "Super and insurance"
  (read it with `client-docs-reader/scripts/read_scope.py --client-folder "<folder>"`);
- `<client>/Brightly/client-docs/facts.json` exists (client-docs-reader has run, which only happens for holistic clients);
- the conversation or scoping-call notes, or the call itself, confirm a scope that includes cash flow, mortgage and debt,
  investment property, investments outside super, tax planning, education funding or wider estate planning.

**Extra sources to read.** The scoping notes PDF (scope, meeting 1 notes), `facts.json` and the
`Client Document Summary - Part N - <date>.docx` from client-docs-reader (documents held, figures, gaps),
and every call transcript (fact-find calls are often separate per partner).

**Extra pre-check items (Step 3).** Raise these when they apply, with a suggested fix as usual:
dependants and their ages (needed for education funding even when insurance is out); each property's value,
owner (person, company or trust) and the loan that secures it; business, trust and rental income; the entity
structure (companies, trusts, trustees); school, start date and fees; anything stated on a call that differs
from a document (the document wins for figures, the call for intentions); documents still outstanding.

**Content JSON.** `section1.holistic.modules` holds one entry per module that is in scope or was discussed,
keyed `cash_flow`, `mortgage_debt`, `investment_property`, `investments_outside_super`, `tax_planning`,
`education_funding`, `wider_estate`:

```json
"holistic": {
  "note": "optional one-line context, e.g. household-level modules shared with the partner's note",
  "modules": {
    "education_funding": {
      "scope": "In Scope",
      "narrative": ["second-person bullets with the client's own words, as for the standard goals"],
      "paraplanning": ["facts the paraplanner needs, each with its source and date"],
      "open_items": ["what is still to confirm, phrased as a question"]
    }
  }
}
```

and `section2.holistic_discussion` holds one prose paragraph per module for the meeting record
(`{"education_funding": "On 29 October the client said…"}`). The builder renders them under
"Holistic Advice — Client Objectives and Paraplanning" (Section 1) and "Holistic Advice Discussion"
(Section 2), in a fixed module order.

**Rules.**
- **Scope labels** follow "Scope precision" above: "In Scope", "Not in Scope — client declined",
  "Not in Scope — not discussed: [ADVISER — reason]", or "Optional extra — not activated" for a package extra the
  client didn't ask for. newsoatool reads declined, not discussed and not activated as out of scope.
- **Record, don't advise.** The KYC records goals, facts and what was said. No strategy, product or tax
  recommendation belongs here; that is the adviser's job in the SOA.
- **Third parties** (a parent receiving trust distributions, a relative on a property title): record the facts
  and the client's stated plan neutrally, and add an open item for the adviser.
- **Couples.** Holistic modules are household-level. Put them in both partners' notes with the same
  `paraplanning` facts, and write each `narrative` from that partner's own words where they spoke to it.
- **Don't name the sections "… Goals".** newsoatool finds the standard goal sections by headings such as
  "Estate Planning Goals"; the builder's holistic headings avoid that word on purpose. Keep it that way.

**Downstream.** `soatool.py --extract-kyc` returns a `holistic` map (`{module: {"scope": "in"|"out", …}}`),
and the SOA pre-flight lists the in-scope modules as a decision: newsoatool doesn't write those sections,
so the paraplanner adds them to the SOA.

## Six verbatim risk profile questions (always use exact wording)

Q1: What did you do with your super during the last big market downturn (such as COVID-19) or other past market crashes? i.e. did you change the way your super was invested?

Q2: Why did you respond to the market crash the way you did?

Q3: Moving forward, how comfortable and confident are you that you wouldn't sell growth assets at possibly temporarily reduced prices, in the event of a significant market crash?

Q4: How much experience do you have with investing?

Q5: Many of the biggest super funds traditionally used a default growth asset allocation of around 70% growth assets but haven't checked with you about what you're trying to achieve nor what your understanding of investing or markets is. Now that you understand more about this, you can choose to have 70% growth assets, less growth assets than this, more growth assets than this (for example 80%, 90% or more than 90% growth assets). What are you most comfortable with?

Q6: A default strategy of 70% growth assets would usually require remaining invested for about 7+ years whereas a strategy of 90% growth assets would require approximately 10+ years. In light of this, how long do you think you could maintain your discipline and successfully follow through with this kind of strategy?

## Quality checks before declaring done

- Pre-flight validation (Step 3) posted to Teams and user replied "proceed" — or no issues were found and generation continued automatically?
- If the Fact Finder was inaccessible: did the paraplanner explicitly say "proceed without fact finder" (not a bare "proceed")? Is every transcript-only financial figure marked unverified in BOTH the note content (further_notes + inline in Section 2) AND the final completion message — never stated as plain fact anywhere?
- Every correction the paraplanner gave in reply to the pre-flight (Step 3.5) actually applied to the data AND recorded in `section1.paraplanning.further_notes`? (No flagged issue silently left unresolved, no override applied without a note.)
- Conversation notes file checked for? (If found, did it contain a product recommendation — and if so, was it used as the first source of truth?)
- Both sections present?
- Estate planning scoped in ("Scoped in — limited to superannuation beneficiary nominations and will") — never "Not in Scope"/"not discussed" — with current nominations per fund, the binding non-lapsing nomination goal, and will advice (obtain one / review and update)?
- All 6 Q&A pairs present — verbatim question text AND client's actual answer (not the question repeated)?
- Risk profile recommendation stated?
- Super fund name(s) and balance(s) match the fact finder?
- "Brightday" spelled correctly throughout?
- Trauma Insurance explicitly stated as scoped in or out in both the paraplanning request and the insurance goals narrative?
- Occupation matched to a title that is **actually on** `references/omni-life-occupation.md`, stated in the pre-check (and confirmed by the paraplanner if it was flagged), and used in the paraplanning insurance field (and Section 2 `personal_insurance` if insurance was discussed)? No occupation class or "can't get cover" statement anywhere?
- Section 1 goals narratives written in second person "you/your"?
- Each goals narrative grounded in what this specific client said — not generic filler that could belong to any client?
- Goals narratives written as bullet-point arrays (not single prose strings) — `narrative` field is a JSON array of strings?
- At least 2–3 direct or partial client quotes per goals section, woven into bullets?
- Each bullet captures one specific, personal point — not generic filler that could belong to any client?
- Section 2 file note written in gendered third person (he/she/his/her) — client's name not repeated in consecutive sentences where a pronoun reads naturally?
- Output .docx saved to the client's SharePoint folder?
