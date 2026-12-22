"""Deletes the app's own temporary folders after CLEANUP_DAYS (default 2) days.

Only folders this app creates in the temp folder are touched (every name starts with u2p_): uploaded
decks, conversion work folders, OCR copies, page pictures. Finished decks in output/ are never touched.
Paused runs older than CLEANUP_DAYS are also forgotten (their uploads are gone by then) and the run
store is compacted afterwards, so deleting runs actually gives the disk space back.

Which folders are swept: the temp folder this process uses, plus any extra folders listed in
CLEANUP_DIRS (semicolon-separated). That matters when the app is started with TEMP pointed somewhere
else than the API or the tests use, because each process can only see its own temp folder.

run() sweeps now. maybe_run() sweeps at most once an hour, so it can be called whenever a run
finishes without doing the work every time.
"""
import os, shutil, tempfile, time
from pathlib import Path

PREFIX = "u2p_"          # every temp folder the app creates starts with this; tests/test_units.py checks it
MIN_SWEEP_SECONDS = 3600  # maybe_run(): at most one sweep an hour

_last_sweep = 0.0


def _roots():
    """Every folder to sweep: this process's temp folder plus anything in CLEANUP_DIRS."""
    roots = {Path(tempfile.gettempdir())}
    for extra in (os.getenv("CLEANUP_DIRS", "") or "").split(";"):
        extra = extra.strip()
        if extra:
            roots.add(Path(extra))
    return roots


def run(days=None):
    """Remove old temp folders. Returns {"removed", "freed_mb", "errors"}."""
    try:
        days = float(os.getenv("CLEANUP_DAYS", "2") if days is None else days)
    except ValueError:
        days = 2.0
    global _last_sweep
    if days <= 0:                      # switched off; still count as swept so maybe_run() stops asking
        _last_sweep = time.time()
        return {"removed": 0, "freed_mb": 0.0, "errors": []}
    cutoff = time.time() - days * 86400
    removed, freed, errors = 0, 0, []
    for root in _roots():
        try:
            entries = list(root.iterdir())
        except OSError as e:
            errors.append(f"{root}: {e}")
            continue
        for p in entries:
            if not p.name.startswith(PREFIX) or not p.is_dir():
                continue
            try:
                if p.stat().st_mtime >= cutoff:
                    continue
                size = sum(f.stat().st_size for f in p.rglob("*") if f.is_file())
                shutil.rmtree(p, ignore_errors=True)
                if not p.exists():
                    removed += 1
                    freed += size
            except OSError as e:
                errors.append(f"{p.name}: {e}")
    errors += _forget_old_runs(cutoff)
    _last_sweep = time.time()
    return {"removed": removed, "freed_mb": round(freed / 1e6, 1), "errors": errors}


def maybe_run():
    """Sweep only if the last sweep was over an hour ago. Returns the report, or None if it was skipped."""
    if time.time() - _last_sweep < MIN_SWEEP_SECONDS:
        return None
    return run()


def _compact(conn):
    """Give the disk space of deleted runs back. The store is in WAL mode, so the write-ahead log has to
    be folded into the file first; VACUUM also cannot run inside a transaction."""
    if conn is None:
        return
    conn.commit()
    level, conn.isolation_level = conn.isolation_level, None
    try:
        conn.execute("PRAGMA wal_checkpoint(TRUNCATE)")
        conn.execute("VACUUM")
    finally:
        conn.isolation_level = level


def _forget_old_runs(cutoff):
    """Drop saved runs (output/runs.sqlite) whose last step is older than the cutoff, then compact the file.
    Returns a list of problems (never raises: a failed sweep must not stop the app from starting)."""
    from datetime import datetime
    from .graph import RUNS_DB, saved_runs
    if not RUNS_DB.exists():
        return []
    saver = problems = None
    try:
        saver = saved_runs()
        latest = {}
        for cp in saver.list(None):
            tid = cp.config["configurable"]["thread_id"]
            ts = datetime.fromisoformat(str(cp.checkpoint.get("ts")).replace("Z", "+00:00")).timestamp()
            latest[tid] = max(latest.get(tid, 0), ts)
        old = [tid for tid, ts in latest.items() if ts < cutoff]
        for tid in old:
            saver.delete_thread(tid)
        if old:  # deleting rows alone never shrinks a SQLite file
            _compact(getattr(saver, "conn", None))
        problems = []
    except Exception as e:
        problems = [f"saved runs: {type(e).__name__}: {str(e)[:200]}"]
    finally:
        conn = getattr(saver, "conn", None)
        if conn is not None:
            try:
                conn.close()
            except Exception:
                pass
    return problems
