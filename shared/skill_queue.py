#!/usr/bin/env python3
"""
skill_queue.py — a single, cross-skill run queue so every skill invocation
(kycnote, inscalc, newsoatool, soatool, client-fee-comparison,
soa-compliance-check, ...) serialises through one global slot, and every
invocation immediately tells the user where it stands instead of going quiet.

WHY (2026-09-07, feature/skill-run-queue): REMEDIATION_2026-08-24.md flagged
this as an open item (F-02/F-05/F-13) — concurrent skill runs on the same Mac
mini cross-kill each other's LibreOffice/Word processes, collide on shared
/tmp paths, and worsen the OneDrive read/write deadlock this session spent a
lot of time on (a second process touching a file while another is mid-write is
exactly the race Workstream 6l/6n hardened against — serialising runs removes
the race instead of just surviving it better). Separately: several real Teams
threads this session showed a paraplanner re-prompting Brightly ("resync",
"skip step") because a run looked stalled with no feedback — the fix for that
is not a faster generator, it's an IMMEDIATE acknowledgement the moment a job
is queued, so "no output yet" reads as "3rd in line, ~6 min" instead of
"broken."

DESIGN CONSTRAINTS (both learned the hard way this session):
  - The queue directory must NEVER live inside the OneDrive-synced tree.
    OneDrive syncing/locking a session's own lock-file writes was the root
    cause of real git corruption earlier this project (a `.git` directory
    inside OneDrive lost its rebase state) — the exact same class of
    interference would corrupt a run queue. Default: ~/.brightly_queue/,
    on local disk, never synced.
  - Every skill here is invoked as one blocking CLI subprocess per run
    (`python3 soatool.py --config ...`), and Brightly already relays stdout
    progress lines live as they're printed (that's how "Reading Fact
    Finder...", "Populating SOA template...", etc. reach Teams today). So
    the queue doesn't need Brightly to poll anything or understand a new
    protocol — it just needs the FIRST thing a skill prints, before any real
    work starts, to be the queue status, flushed immediately. That's the
    entire integration surface for callers: wrap the body of main() in
    `with skill_queue.acquire(SKILL_NAME) as ticket: ...`.

CONCURRENCY MODEL: exactly one ticket may be RUNNING at a time, system-wide,
across every skill. Everyone else WAITS in FIFO order (by enqueue time).
This is deliberately simple (a single global lock, not per-skill queues) —
the collision classes above (LibreOffice/Word cross-kill, shared /tmp, OneDrive
races) aren't scoped to one skill, so neither is the fix.

CRASH RECOVERY (in-process mode): a ticket is considered dead (skip it, don't
wait on it, don't let it block the queue forever) if its process is no longer
alive (os.kill(pid, 0) — valid since every ticket is always on this same
machine) OR its heartbeat is older than `stale_after` seconds. A waiting job
updates its own heartbeat every poll; a running job's heartbeat is implicitly
current because a live PID check is always tried first — the heartbeat is the
fallback for the rare case a PID gets reused by an unrelated process after a
crash.

A SECOND INTEGRATION MODE, for skills that AREN'T one long-lived process:
kycnote/inscalc/client-fee-comparison/soa-compliance-check each run as a
SEQUENCE of separate `python3 script.py` calls per their SKILL.md — there's no
single Python function spanning the whole workflow to wrap in a `with`. For
these, Brightly runs this file itself as a CLI, once at the start and once at
the end of the whole workflow:
    python3 shared/skill_queue.py --begin kycnote   # blocks, announces, then
                                                     # prints "TOKEN: <token>"
                                                     # and exits once it's this
                                                     # job's turn
    ... the actual multi-step workflow runs here, as normal ...
    python3 shared/skill_queue.py --end <token>     # releases the slot

Because `--begin` and `--end` are necessarily DIFFERENT processes (the one
that acquired the slot has already exited by the time real work starts), PID
liveness can't be used to detect a crash here — there's no single PID to check
against. These "external" tickets are instead considered stale purely by a
time ceiling (`max_hold_seconds`, default 30 min): if a workflow crashes or
Brightly forgets to call `--end`, the slot frees itself after that ceiling
rather than wedging the queue forever. Set it generously above what the
slowest real workflow needs — this is a safety net for "abandoned", not a
target duration.

ETA: a small persisted stats file (stats.json in the same queue dir) tracks a
running average completed-run duration per skill name, updated by
`record_duration()` when a job finishes (success or failure — either still
tells you roughly how long that skill takes). Announced ETA = sum of the
average duration of every job strictly ahead of this one (the currently
running job, if any, plus every waiting job ahead) — an estimate, always
labelled as one, never a promise.
"""
import json
import os
import sys
import time
import uuid
from contextlib import contextmanager

DEFAULT_QUEUE_DIR = os.path.join(os.path.expanduser("~"), ".brightly_queue")
DEFAULT_FALLBACK_ESTIMATE_SECONDS = 5 * 60  # used for a skill with no history yet
DEFAULT_POLL_SECONDS = 5
DEFAULT_STALE_AFTER_SECONDS = 120
DEFAULT_REANNOUNCE_EVERY_SECONDS = 30
DEFAULT_MAX_HOLD_SECONDS = 30 * 60  # "external" (--begin/--end) mode only


def _queue_dir(queue_dir=None):
    d = queue_dir or os.environ.get("BRIGHTLY_QUEUE_DIR") or DEFAULT_QUEUE_DIR
    os.makedirs(d, exist_ok=True)
    return d


def _tickets_dir(queue_dir):
    d = os.path.join(queue_dir, "tickets")
    os.makedirs(d, exist_ok=True)
    return d


def _stats_path(queue_dir):
    return os.path.join(queue_dir, "stats.json")


def _pid_alive(pid):
    if pid is None:
        return False
    try:
        os.kill(pid, 0)
        return True
    except ProcessLookupError:
        return False
    except PermissionError:
        return True  # exists, just not ours to signal — still alive
    except OSError:
        return False


def _read_json(path, default):
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return default


def _write_json_atomic(path, data):
    tmp = f"{path}.{uuid.uuid4().hex}.tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f)
    os.replace(tmp, path)


def load_stats(queue_dir=None):
    return _read_json(_stats_path(_queue_dir(queue_dir)), {})


def record_duration(skill_name, seconds, queue_dir=None):
    """Update the running-average duration for `skill_name`. Never raises —
    a failure to persist stats degrades ETA accuracy, never a run."""
    try:
        d = _queue_dir(queue_dir)
        stats = load_stats(d)
        entry = stats.get(skill_name, {"avg_seconds": seconds, "n": 0})
        n = entry.get("n", 0)
        avg = entry.get("avg_seconds", seconds)
        new_n = n + 1
        new_avg = avg + (seconds - avg) / new_n  # running mean, no full history kept
        stats[skill_name] = {"avg_seconds": new_avg, "n": new_n}
        _write_json_atomic(_stats_path(d), stats)
    except Exception:
        pass


def _estimate_seconds(skill_name, stats):
    entry = stats.get(skill_name)
    if entry and entry.get("n", 0) > 0:
        return entry["avg_seconds"]
    return DEFAULT_FALLBACK_ESTIMATE_SECONDS


def _format_eta(seconds):
    seconds = max(0, int(seconds))
    if seconds < 60:
        return "under a minute"
    minutes = round(seconds / 60)
    if minutes <= 1:
        return "about a minute"
    if minutes < 60:
        return f"about {minutes} minutes"
    hours = minutes / 60
    return f"about {hours:.1f} hours"


class Ticket:
    def __init__(self, path, data):
        self.path = path
        self.data = data

    @property
    def skill(self):
        return self.data["skill"]

    @property
    def enqueued_at(self):
        return self.data["enqueued_at"]

    @property
    def pid(self):
        return self.data["pid"]


def _list_valid_tickets(tickets_dir, stale_after, max_hold_seconds=DEFAULT_MAX_HOLD_SECONDS):
    """All tickets that are still genuinely in play, sorted oldest-enqueued
    first. Stale tickets are deleted here so they never block the queue —
    "stale" means different things per ticket mode:
      - "process" (the default, in-process `acquire()` mode): dead if its PID
        is gone AND its heartbeat is older than `stale_after` seconds.
      - "external" (the CLI --begin/--end mode): there is no PID to check (see
        the module docstring) — dead purely if it's been held longer than
        `max_hold_seconds` since it started running, or (if never marked
        started — still waiting) since it was enqueued.
    """
    now = time.time()
    out = []
    try:
        names = os.listdir(tickets_dir)
    except OSError:
        names = []
    for name in names:
        path = os.path.join(tickets_dir, name)
        data = _read_json(path, None)
        if not data:
            continue
        if data.get("mode") == "external":
            anchor = data.get("started_at") or data.get("enqueued_at", 0)
            stale = (now - anchor) > max_hold_seconds
        else:
            alive = _pid_alive(data.get("pid"))
            fresh = (now - data.get("heartbeat", 0)) < stale_after
            stale = not alive and not fresh
        if stale:
            try:
                os.unlink(path)
            except OSError:
                pass
            continue
        out.append(Ticket(path, data))
    out.sort(key=lambda t: t.enqueued_at)
    return out


def _seconds_left_for(ticket, stats, now):
    """Estimated remaining time for `ticket`. If it's already running
    (`started_at` set — see acquire()), subtract elapsed time from the
    skill's average duration instead of counting a full average — otherwise
    a job that's 90% done still looks like a brand-new job to everyone behind
    it in the queue, and the ETA only ever gets worse as you wait, never
    better. Floored at a small fraction of the average so a long-overrunning
    job doesn't report an ETA of ~0 for whoever's behind it."""
    avg = _estimate_seconds(ticket.skill, stats)
    started_at = ticket.data.get("started_at")
    if started_at is None:
        return avg
    elapsed = now - started_at
    floor = avg * 0.1
    return max(floor, avg - elapsed)


def _my_rank_and_eta(tickets, my_path, stats):
    """1-indexed position among all valid tickets (running job, if any, counts
    as position 1 and is always "ahead"), plus the summed estimated seconds of
    every ticket strictly ahead of this one."""
    now = time.time()
    ahead_seconds = 0.0
    position = None
    for i, t in enumerate(tickets):
        if t.path == my_path:
            position = i + 1
            break
        ahead_seconds += _seconds_left_for(t, stats, now)
    total = len(tickets)
    return position, total, ahead_seconds


def _default_announce(message):
    print(message, flush=True)


@contextmanager
def acquire(skill_name, *, queue_dir=None, poll_seconds=DEFAULT_POLL_SECONDS,
            stale_after=DEFAULT_STALE_AFTER_SECONDS,
            reannounce_every=DEFAULT_REANNOUNCE_EVERY_SECONDS,
            announce=_default_announce):
    """
    Register `skill_name` in the shared run queue, announce its position and a
    rough ETA immediately (before any real work starts), block until it's this
    job's turn (re-announcing if its position changes while waiting), then
    yield. The ticket is always removed on the way out, success or exception.

    `announce` receives one string at a time (default: print with flush=True —
    the same mechanism every skill already uses for progress lines, so this
    needs no new plumbing on the Brightly/Teams side). Pass a no-op to run
    silently (e.g. in tests).

    Usage (wraps the body of a skill's main()):
        with skill_queue.acquire("newsoatool"):
            ... existing generation code, unchanged ...
    """
    d = _queue_dir(queue_dir)
    tdir = _tickets_dir(d)
    now = time.time()
    ticket_path = os.path.join(tdir, f"{now:.6f}_{os.getpid()}_{skill_name}.json")
    data = {"skill": skill_name, "pid": os.getpid(), "enqueued_at": now,
            "heartbeat": now}
    _write_json_atomic(ticket_path, data)

    started = time.time()
    try:
        stats = load_stats(d)
        tickets = _list_valid_tickets(tdir, stale_after)
        position, total, ahead_seconds = _my_rank_and_eta(tickets, ticket_path, stats)
        if position and position > 1:
            announce(
                f"⏳ Brightly is working through the queue — you're {position} of "
                f"{total}. Estimated wait: {_format_eta(ahead_seconds)}."
            )
        else:
            announce("Brightly is starting on this now.")

        last_announced_position = position
        last_reannounce = time.time()
        while True:
            tickets = _list_valid_tickets(tdir, stale_after)
            position, total, ahead_seconds = _my_rank_and_eta(tickets, ticket_path, stats)
            if position == 1 or position is None:
                # position is None only if our own ticket vanished (shouldn't
                # happen — treat as "go", the caller's own work will fail
                # loudly if something is genuinely wrong instead of hanging).
                break
            now = time.time()
            if (position != last_announced_position
                    or now - last_reannounce >= reannounce_every):
                announce(
                    f"⏳ Still waiting — now {position} of {total} in the queue. "
                    f"Estimated wait: {_format_eta(ahead_seconds)}."
                )
                last_announced_position = position
                last_reannounce = now
            data["heartbeat"] = now
            _write_json_atomic(ticket_path, data)
            time.sleep(poll_seconds)

        # Mark when real work actually begins (distinct from enqueued_at) so
        # anyone still waiting behind us can estimate our REMAINING time
        # instead of a fresh full average — see _seconds_left_for().
        data["started_at"] = time.time()
        data["heartbeat"] = data["started_at"]
        _write_json_atomic(ticket_path, data)

        yield Ticket(ticket_path, data)
        record_duration(skill_name, time.time() - started, queue_dir=d)
    except BaseException:
        record_duration(skill_name, time.time() - started, queue_dir=d)
        raise
    finally:
        try:
            os.unlink(ticket_path)
        except OSError:
            pass


def queue_snapshot(queue_dir=None, stale_after=DEFAULT_STALE_AFTER_SECONDS,
                   max_hold_seconds=DEFAULT_MAX_HOLD_SECONDS):
    """Read-only view of the current queue — for a status command / dashboard,
    never for control flow. [{skill, position, waiting_seconds}, ...]."""
    d = _queue_dir(queue_dir)
    tickets = _list_valid_tickets(_tickets_dir(d), stale_after, max_hold_seconds)
    now = time.time()
    return [
        {"skill": t.skill, "position": i + 1,
         "waiting_seconds": now - t.enqueued_at}
        for i, t in enumerate(tickets)
    ]


def cli_begin(skill_name, *, queue_dir=None, poll_seconds=DEFAULT_POLL_SECONDS,
              max_hold_seconds=DEFAULT_MAX_HOLD_SECONDS,
              reannounce_every=DEFAULT_REANNOUNCE_EVERY_SECONDS,
              announce=_default_announce):
    """The --begin half of the external (multi-step-workflow) mode: register,
    announce, wait for this job's turn, then print the token this ticket needs
    to be released with and return it. Deliberately does NOT use a `with` —
    the caller is a whole separate CLI invocation that exits immediately after
    this returns; the actual multi-step workflow runs afterwards, as its own
    processes, and must call cli_end(token) when done."""
    d = _queue_dir(queue_dir)
    tdir = _tickets_dir(d)
    now = time.time()
    token = f"{now:.6f}_{os.getpid()}_{skill_name}.json"
    ticket_path = os.path.join(tdir, token)
    data = {"skill": skill_name, "pid": os.getpid(), "enqueued_at": now,
            "heartbeat": now, "mode": "external"}
    _write_json_atomic(ticket_path, data)

    stats = load_stats(d)
    tickets = _list_valid_tickets(tdir, DEFAULT_STALE_AFTER_SECONDS, max_hold_seconds)
    position, total, ahead_seconds = _my_rank_and_eta(tickets, ticket_path, stats)
    if position and position > 1:
        announce(
            f"⏳ Brightly is working through the queue — you're {position} of "
            f"{total}. Estimated wait: {_format_eta(ahead_seconds)}."
        )
    else:
        announce("Brightly is starting on this now.")

    last_announced_position = position
    last_reannounce = time.time()
    while True:
        tickets = _list_valid_tickets(tdir, DEFAULT_STALE_AFTER_SECONDS, max_hold_seconds)
        position, total, ahead_seconds = _my_rank_and_eta(tickets, ticket_path, stats)
        if position == 1 or position is None:
            break
        now = time.time()
        if (position != last_announced_position
                or now - last_reannounce >= reannounce_every):
            announce(
                f"⏳ Still waiting — now {position} of {total} in the queue. "
                f"Estimated wait: {_format_eta(ahead_seconds)}."
            )
            last_announced_position = position
            last_reannounce = now
        time.sleep(poll_seconds)

    data["started_at"] = time.time()
    _write_json_atomic(ticket_path, data)
    return token


def cli_end(token, *, queue_dir=None):
    """The --end half: release the slot a matching cli_begin() acquired.
    Idempotent and silent on a missing/already-released token — a workflow
    that calls --end after something else already cleaned up (the
    max_hold_seconds ceiling, a manual clear) shouldn't be treated as an
    error."""
    d = _queue_dir(queue_dir)
    tdir = _tickets_dir(d)
    safe_token = os.path.basename(token)  # never allow a path out of tickets_dir
    ticket_path = os.path.join(tdir, safe_token)
    data = _read_json(ticket_path, None)
    if data and data.get("started_at"):
        record_duration(data["skill"], time.time() - data["started_at"], queue_dir=d)
    try:
        os.unlink(ticket_path)
    except OSError:
        pass


if __name__ == "__main__":
    import argparse

    _p = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    _p.add_argument("--begin", metavar="SKILL_NAME",
                     help="Register + wait for this skill's turn, then print "
                          "TOKEN: <token> and exit 0.")
    _p.add_argument("--end", metavar="TOKEN",
                     help="Release the slot acquired by a matching --begin.")
    _p.add_argument("--max-hold-seconds", type=int, default=DEFAULT_MAX_HOLD_SECONDS,
                     help=f"--begin only: how long a slot can be held before "
                          f"it's treated as abandoned (default "
                          f"{DEFAULT_MAX_HOLD_SECONDS}s).")
    _args = _p.parse_args()

    if _args.begin:
        _token = cli_begin(_args.begin, max_hold_seconds=_args.max_hold_seconds)
        print(f"TOKEN: {_token}", flush=True)
    elif _args.end:
        cli_end(_args.end)
    else:
        # Ad hoc: `python3 skill_queue.py` with no flags prints the current
        # queue and exits — a quick status check, never for control flow.
        for row in queue_snapshot():
            print(f"{row['position']}. {row['skill']} "
                  f"(waiting {row['waiting_seconds']:.0f}s)")
