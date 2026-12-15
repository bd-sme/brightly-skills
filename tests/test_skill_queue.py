#!/usr/bin/env python3
"""
Acceptance tests for shared/skill_queue.py (feature/skill-run-queue,
2026-09-07) — the cross-skill run queue that serialises every skill invocation
through one global slot and immediately tells the user their queue position
and a rough ETA, instead of going quiet.

Run: python3 tests/test_skill_queue.py
"""
import os
import sys
import time
import threading
import tempfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "shared"))


def _fresh_queue_dir(tmp):
    d = os.path.join(tmp, "queue")
    os.makedirs(d, exist_ok=True)
    return d


def test_single_job_starts_immediately(failures):
    import skill_queue as sq
    with tempfile.TemporaryDirectory() as tmp:
        qd = _fresh_queue_dir(tmp)
        messages = []
        with sq.acquire("newsoatool", queue_dir=qd, poll_seconds=0.05,
                         announce=messages.append):
            pass
        if not messages or "starting" not in messages[0].lower():
            failures.append(f"expected an immediate 'starting now' style message "
                             f"for a lone job, got: {messages!r}")
        # ticket must be cleaned up afterwards
        remaining = sq.queue_snapshot(queue_dir=qd)
        if remaining:
            failures.append(f"expected the ticket to be removed after the "
                             f"'with' block exits, still queued: {remaining!r}")


def test_ticket_cleaned_up_on_exception(failures):
    import skill_queue as sq
    with tempfile.TemporaryDirectory() as tmp:
        qd = _fresh_queue_dir(tmp)
        try:
            with sq.acquire("kycnote", queue_dir=qd, poll_seconds=0.05,
                             announce=lambda m: None):
                raise RuntimeError("simulated failure mid-run")
        except RuntimeError:
            pass
        remaining = sq.queue_snapshot(queue_dir=qd)
        if remaining:
            failures.append(f"expected the ticket removed even after an "
                             f"exception, still queued: {remaining!r}")
        # duration should still have been recorded (a failed run still tells
        # you roughly how long that skill takes before it errors)
        stats = sq.load_stats(queue_dir=qd)
        if "kycnote" not in stats:
            failures.append("expected record_duration to fire even on failure")


def test_second_job_waits_and_reports_position(failures):
    import skill_queue as sq
    with tempfile.TemporaryDirectory() as tmp:
        qd = _fresh_queue_dir(tmp)
        first_running = threading.Event()
        release_first = threading.Event()
        second_messages = []

        def _first():
            with sq.acquire("inscalc", queue_dir=qd, poll_seconds=0.05,
                             announce=lambda m: None):
                first_running.set()
                release_first.wait(timeout=5)

        def _second():
            first_running.wait(timeout=5)
            with sq.acquire("newsoatool", queue_dir=qd, poll_seconds=0.05,
                             announce=second_messages.append):
                pass

        t1 = threading.Thread(target=_first)
        t2 = threading.Thread(target=_second)
        t1.start()
        t1_started = first_running.wait(timeout=5)
        if not t1_started:
            failures.append("first job never reported as running")
        t2.start()
        time.sleep(0.3)  # let the second job register + announce its position
        if not second_messages or "2 of 2" not in second_messages[0]:
            failures.append(f"expected the second job to announce '2 of 2', "
                             f"got: {second_messages!r}")
        release_first.set()
        t1.join(timeout=5)
        t2.join(timeout=5)


def test_stale_ticket_from_a_dead_pid_does_not_block_the_queue(failures):
    import skill_queue as sq
    import json
    with tempfile.TemporaryDirectory() as tmp:
        qd = _fresh_queue_dir(tmp)
        tdir = os.path.join(qd, "tickets")
        os.makedirs(tdir, exist_ok=True)
        # A ticket for a PID that (almost certainly) doesn't exist, with a
        # heartbeat far in the past — simulates a crashed/killed holder.
        dead_ticket = os.path.join(tdir, "1.0_999999_ghost.json")
        with open(dead_ticket, "w", encoding="utf-8") as f:
            json.dump({"skill": "ghost", "pid": 999999,
                       "enqueued_at": 1.0, "heartbeat": 1.0}, f)

        messages = []
        with sq.acquire("newsoatool", queue_dir=qd, poll_seconds=0.05,
                         stale_after=1, announce=messages.append):
            pass
        if not messages or "starting" not in messages[0].lower():
            failures.append(f"expected the dead ticket to be ignored and this "
                             f"job to start immediately, got: {messages!r}")
        if os.path.exists(dead_ticket):
            failures.append("expected the stale ticket file to be cleaned up")


def test_eta_uses_recorded_average_duration(failures):
    import skill_queue as sq
    with tempfile.TemporaryDirectory() as tmp:
        qd = _fresh_queue_dir(tmp)
        sq.record_duration("newsoatool", 300, queue_dir=qd)  # 5 min average
        sq.record_duration("newsoatool", 300, queue_dir=qd)

        stats = sq.load_stats(queue_dir=qd)
        eta = sq._estimate_seconds("newsoatool", stats)
        if abs(eta - 300) > 1:
            failures.append(f"expected the running average to converge on "
                             f"~300s, got {eta!r}")

        release = threading.Event()
        second_messages = []

        def _first():
            with sq.acquire("newsoatool", queue_dir=qd, poll_seconds=0.05,
                             announce=lambda m: None):
                release.wait(timeout=5)

        t1 = threading.Thread(target=_first)
        t1.start()
        time.sleep(0.2)
        with sq.acquire("newsoatool", queue_dir=qd, poll_seconds=0.05,
                         announce=second_messages.append):
            pass
        if not second_messages or "5 minutes" not in second_messages[0]:
            failures.append(f"expected the second job's ETA to reflect the "
                             f"~5 minute recorded average, got: "
                             f"{second_messages!r}")
        release.set()
        t1.join(timeout=5)


def test_running_job_reports_remaining_not_full_average(failures):
    """A job that's already 80% through its average duration should show the
    REMAINING time to whoever's waiting behind it, not a fresh full average."""
    import skill_queue as sq
    with tempfile.TemporaryDirectory() as tmp:
        qd = _fresh_queue_dir(tmp)
        sq.record_duration("newsoatool", 100, queue_dir=qd)

        release = threading.Event()

        def _first():
            with sq.acquire("newsoatool", queue_dir=qd, poll_seconds=0.05,
                             announce=lambda m: None):
                time.sleep(0.3)  # simulate being partway through its run
                release.wait(timeout=5)

        t1 = threading.Thread(target=_first)
        t1.start()
        time.sleep(0.35)  # let job 1 start and get marked started_at
        second_messages = []
        with sq.acquire("newsoatool", queue_dir=qd, poll_seconds=0.05,
                         announce=second_messages.append):
            pass
        release.set()
        t1.join(timeout=5)
        if not second_messages:
            failures.append("expected an announce message for the second job")
            return
        if "under a minute" not in second_messages[0] and "about a minute" not in second_messages[0]:
            failures.append(f"expected a much-reduced ETA (job 1 already "
                             f"partway through a 100s average), got: "
                             f"{second_messages[0]!r}")


def test_external_begin_end_cycle(failures):
    """The --begin/--end mode for skills that run as a sequence of separate
    script invocations rather than one long-lived process."""
    import skill_queue as sq
    with tempfile.TemporaryDirectory() as tmp:
        qd = _fresh_queue_dir(tmp)
        messages = []
        token = sq.cli_begin("kycnote", queue_dir=qd, poll_seconds=0.05,
                              announce=messages.append)
        if not messages or "starting" not in messages[0].lower():
            failures.append(f"expected an immediate start for a lone external "
                             f"job, got: {messages!r}")
        snap = sq.queue_snapshot(queue_dir=qd)
        if not snap:
            failures.append("expected the external ticket to still be held "
                             "after --begin (released only by --end)")
        sq.cli_end(token, queue_dir=qd)
        snap_after = sq.queue_snapshot(queue_dir=qd)
        if snap_after:
            failures.append(f"expected --end to release the slot, still "
                             f"queued: {snap_after!r}")


def test_external_mode_ignores_dead_pid_but_respects_hold_ceiling(failures):
    """An external ticket has no single owning process to check liveness
    against (see the module docstring) — it must NOT be treated as stale just
    because its recorded pid isn't running, only once it's been held past
    max_hold_seconds."""
    import skill_queue as sq
    with tempfile.TemporaryDirectory() as tmp:
        qd = _fresh_queue_dir(tmp)
        token = sq.cli_begin("kycnote", queue_dir=qd, poll_seconds=0.05,
                              announce=lambda m: None)
        # Still well within the hold ceiling — must still be queued/held.
        snap = sq.queue_snapshot(queue_dir=qd, stale_after=1)
        if not snap:
            failures.append("expected an external ticket to survive on PID "
                             "liveness alone being irrelevant to it")

        # Now simulate it having been held far too long.
        messages = []
        second_token = sq.cli_begin("inscalc", queue_dir=qd, poll_seconds=0.05,
                                     max_hold_seconds=0, announce=messages.append)
        if not messages or "starting" not in messages[0].lower():
            failures.append(f"expected the abandoned (0s ceiling) first ticket "
                             f"to be swept aside so the second job starts "
                             f"immediately, got: {messages!r}")
        sq.cli_end(second_token, queue_dir=qd)


def test_format_eta_reads_naturally(failures):
    import skill_queue as sq
    cases = [
        (10, "under a minute"),
        (90, "about 2 minutes"),
        (65, "about a minute"),
        (7200, "about 2.0 hours"),
    ]
    for seconds, expected in cases:
        got = sq._format_eta(seconds)
        if got != expected:
            failures.append(f"_format_eta({seconds}) = {got!r}, expected {expected!r}")


def main():
    failures = []
    test_single_job_starts_immediately(failures)
    test_ticket_cleaned_up_on_exception(failures)
    test_second_job_waits_and_reports_position(failures)
    test_stale_ticket_from_a_dead_pid_does_not_block_the_queue(failures)
    test_eta_uses_recorded_average_duration(failures)
    test_format_eta_reads_naturally(failures)

    if failures:
        print("FAIL: skill_queue acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: skill_queue acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
