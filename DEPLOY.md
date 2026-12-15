# Deploying skills to Brightly

Merging a PR to `master` updates the **repo**. It does **not** update the skills
Brightly actually runs — those live in the OpenClaw workspace on the Mac mini
(`~/.openclaw/workspace/skills/`). Deploy is a separate, explicit step. Two traps
have already bitten us; this note exists so they don't again.

## The two traps

1. **A full `git pull` drags in everything.** Pulling all of `master` into the
   live workspace to ship one skill also lands every other change on `master` at
   once — other skills, fixtures, shared utils — onto production in one shot. To
   deploy **one** skill, copy just its folder.
2. **A merge can capture only part of a branch.** If a PR is merged while its
   branch is mid-update, master can end up with only the first commit. Always
   confirm the merge actually contains the branch tip (below), and verify on the
   device with a concrete artefact — never trust a chat summary that says "done".

## Deploy one skill (preferred)

From a fresh, up-to-date clone of `master`, copy just the skill folder into the
live workspace, then reload:

```bash
WS=$(dirname "$(find ~ -type d -name kycnote -path '*skills*' 2>/dev/null | head -1)")   # live workspace
TMP=$(mktemp -d); git clone --depth 1 https://github.com/Brightday-Aus/brightly-skills "$TMP"
cp -R "$TMP/<skill-name>" "$WS/"
openclaw gateway restart    # or send /new in the chat interface
```

## Update everything (only when you intend to)

If the live workspace is itself a git checkout and you deliberately want all of
`master`:

```bash
cd "$WS"
git status                       # MUST be clean first — stash real local edits, don't pop over new master
git pull --ff-only origin master
openclaw gateway restart
```

`--ff-only` refuses to create a messy merge; if it refuses, the workspace has
diverged — resolve that deliberately, don't force.

## Always verify on the device (not from a summary)

After any deploy, confirm with artefacts, not prose:

```bash
ls "$WS/<skill-name>/scripts"                       # files are actually present
python3 "$WS/<skill-name>/tests/smoke_test.py"      # tests pass (check the count is the current one)
grep -rl <a-symbol-from-the-new-code> "$WS"         # the new code is really there
```

## Confirm a merge included the whole branch (before deploying)

```bash
git fetch origin
git log --oneline origin/master..origin/<feature-branch>   # should be EMPTY if fully merged
```

If that lists commits, the merge was partial — open a follow-up PR from the branch
into `master` before deploying.

## Local edits on the live workspace

The live workspace tends to accumulate local, uncommitted edits (device-side
fixes). Before pulling, `git stash` them; afterwards, **back the stash up to a
patch and check whether master already has the change before popping** — popping
an old snapshot over newer master causes regressions:

```bash
git stash show -p stash@{0} > ~/stash-backup-$(date +%Y%m%d).patch
# if the change is already on master, drop it; if not, get it into the repo via a PR
```
