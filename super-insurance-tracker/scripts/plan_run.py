#!/usr/bin/env python3
"""
plan_run.py -- decide which clients to process this run, split into batches,
and estimate time + cost. Backs the incremental / cost-flag / batching behaviour
of the "run book update" skill.

It compares the clients in scope (from the manifest) against the last run's
ledger (the canonical rows JSON written by build_tracker.py). By default a client
that was already run is SKIPPED — only clients not yet in the ledger are
processed. Pass --recheck to force every in-scope client to be (re)processed.

Usage:
  python plan_run.py --manifest /tmp/manifest.json \
      --ledger "<.../Client Folders/Brightly/Super_Insurance_Tracker_rows.json>" \
      --batch-size 30 --workdir /tmp/tracker_run
  # force a refresh of clients even if already run:
  python plan_run.py --manifest ... --ledger ... --recheck
  # scope to some clients:
  python plan_run.py --manifest ... --ledger ... --list "Client One,Client Two"

Writes into --workdir: batch_NN_clients.json (one per batch) and run_plan.json.
Prints a human-readable plan incl. the time/$ estimate to confirm with the user.

Estimates are ROUGH and based on observed runs (~22k tokens & ~1 min per client).
Adjust the constants below to your plan's pricing.
"""
import argparse, json, math, os, sys

# --- estimate constants (rough; tune to taste) ---------------------------
TOKENS_PER_CLIENT = 22_000     # observed: ~190k tokens / 9 clients in a batch
USD_PER_MTOK = 25.0            # blended $/million tokens (input-heavy workload)
SECONDS_PER_CLIENT = 60        # wall-clock per client within a batch agent
CONCURRENT_AGENTS = 5          # batches run ~5 at a time in a wave
BATCH_CAP = 30                 # hard maximum batch size the skill will allow


def is_run(row):
    """A ledger row counts as already-run if it carries a _run_date stamp."""
    return bool(row.get("_run_date"))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--manifest", required=True)
    ap.add_argument("--ledger", help="Prior run's canonical rows JSON (skip already-run)")
    ap.add_argument("--recheck", action="store_true",
                    help="Re-process in-scope clients even if already run")
    ap.add_argument("--client", help="Single client (partial match)")
    ap.add_argument("--list", dest="names", help="Comma-separated client names")
    ap.add_argument("--batch-size", type=int, default=0,
                    help=f"Split into batches of at most this many (hard cap {BATCH_CAP}; 0 = one batch)")
    ap.add_argument("--workdir", default="/tmp/tracker_run")
    args = ap.parse_args()

    man = json.load(open(args.manifest, encoding="utf-8"))
    in_scope = [c["name"] for c in man["clients"]]

    # apply optional client/list scope on top of the manifest
    if args.client:
        w = args.client.lower()
        in_scope = [n for n in in_scope if w in n.lower()]
    elif args.names:
        wanted = [x.strip().lower() for x in args.names.split(",") if x.strip()]
        in_scope = [n for n in in_scope if any(w in n.lower() for w in wanted)]

    # which are already run?
    done = set()
    if args.ledger and os.path.exists(args.ledger) and not args.recheck:
        led = json.load(open(args.ledger, encoding="utf-8"))
        led_rows = led.get("rows", led) if isinstance(led, dict) else led
        done = {r["client_name"] for r in led_rows if r.get("client_name") and is_run(r)}

    to_process = [n for n in in_scope if n not in done]
    skipped = [n for n in in_scope if n in done]

    # batching
    bs = args.batch_size
    if bs and bs > BATCH_CAP:
        print(f"NOTE: batch size {bs} exceeds cap; clamped to {BATCH_CAP}.")
        bs = BATCH_CAP
    if not bs:
        batches = [to_process] if to_process else []
    else:
        batches = [to_process[i:i + bs] for i in range(0, len(to_process), bs)]

    # estimate (for the clients we will actually process)
    n = len(to_process)
    est_tokens = n * TOKENS_PER_CLIENT
    est_cost = est_tokens / 1_000_000 * USD_PER_MTOK
    waves = math.ceil(len(batches) / CONCURRENT_AGENTS) if batches else 0
    per_batch = max((len(b) for b in batches), default=0)
    est_minutes = (waves * per_batch * SECONDS_PER_CLIENT) / 60 if bs else \
                  (n * SECONDS_PER_CLIENT / CONCURRENT_AGENTS) / 60

    os.makedirs(args.workdir, exist_ok=True)
    for i, b in enumerate(batches, 1):
        json.dump(b, open(os.path.join(args.workdir, f"batch_{i:02d}_clients.json"),
                          "w", encoding="utf-8"), indent=1)
    plan = {
        "in_scope": len(in_scope), "already_run_skipped": len(skipped),
        "to_process": n, "recheck": args.recheck,
        "batch_size": bs or n, "num_batches": len(batches),
        "estimate": {"tokens": est_tokens, "usd": round(est_cost, 2),
                     "minutes": round(est_minutes, 1)},
        "batches": batches, "skipped_clients": skipped,
    }
    json.dump(plan, open(os.path.join(args.workdir, "run_plan.json"),
                         "w", encoding="utf-8"), indent=1)

    # human summary to confirm with the user
    print("\n===== BOOK UPDATE - RUN PLAN =====")
    print(f"In scope:            {len(in_scope)} client(s)")
    if skipped and not args.recheck:
        print(f"Already run (skip):  {len(skipped)}  (use 'check'/'recheck' to refresh these)")
    if args.recheck:
        print("Recheck: ON - re-processing every in-scope client")
    print(f"To process now:      {n} client(s)")
    if bs:
        print(f"Batches:             {len(batches)} x up to {bs}")
    print("\n--- estimate (ROUGH) ---")
    print(f"  approx tokens:  ~{est_tokens:,}")
    print(f"  approx cost:    ~${est_cost:,.2f} USD   (@ ${USD_PER_MTOK}/M tokens)")
    print(f"  approx time:    ~{est_minutes:.0f} min   (~{SECONDS_PER_CLIENT}s/client, ~{CONCURRENT_AGENTS} in parallel)")
    print("  (estimates are indicative; actual cost depends on document sizes & model)")
    print(f"\nBatch lists + run_plan.json written to: {args.workdir}")
    if n == 0:
        print("\nNothing to process — the book is already up to date. "
              "Add 'check <client>' or 'recheck' to refresh.")


if __name__ == "__main__":
    main()
