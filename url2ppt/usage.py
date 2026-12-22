"""Model usage log, cost estimate and rate limits (SQLite file, no server needed).

Every AI call is recorded: time, provider, model, purpose, tokens in/out, seconds, success.
Every run is recorded too, and new runs are refused above the limits set in .env:

  MAX_RUNS_PER_HOUR=20        MAX_RUNS_PER_DAY=100        MAX_LLM_CALLS_PER_MINUTE=20
  PRICE_<PROVIDER>_IN / PRICE_<PROVIDER>_OUT   US$ per 1M tokens (default 0: free tiers and Ollama)

Set a limit to 0 to switch it off.

Provider quotas (the providers' own free-tier limits, not this app's):
- Groq and OpenRouter send their limits with every answer (x-ratelimit-* headers). The latest values
  are stored per provider and model: requests left today, tokens left this minute, and when they reset.
- Gemini and Ollama send none. Every "limit reached" (HTTP 429) answer is stored with its message, and
  you can enter the published free-tier limits in .env to compare today's use against them:
  QUOTA_<PROVIDER>_PER_MINUTE / QUOTA_<PROVIDER>_PER_DAY   (requests), e.g. QUOTA_GEMINI_PER_DAY=1000
"""
import json, os, re, sqlite3, threading, time
from contextlib import contextmanager
from pathlib import Path

DB = Path(os.getenv("USAGE_DB", "output/usage.db"))
_lock = threading.Lock()


class RateLimitError(RuntimeError):
    pass


@contextmanager
def _conn():
    """The usage database, committed on the way out and always closed.

    `with sqlite3.connect(...) as c` only opens and closes a transaction -- it leaves the connection
    (and its file handle) to the garbage collector, which raises ResourceWarning and holds the file
    open longer than it needs to be. This wrapper keeps the same commit-or-roll-back behaviour and
    closes the connection as well.
    """
    DB.parent.mkdir(parents=True, exist_ok=True)
    c = sqlite3.connect(DB, timeout=10)
    try:
        c.execute("""CREATE TABLE IF NOT EXISTS calls (ts REAL, provider TEXT, model TEXT, purpose TEXT,
                     tokens_in INTEGER, tokens_out INTEGER, seconds REAL, ok INTEGER, estimated INTEGER)""")
        c.execute("CREATE TABLE IF NOT EXISTS runs (ts REAL, mode TEXT, run_id TEXT)")
        c.execute("""CREATE TABLE IF NOT EXISTS quotas (provider TEXT, model TEXT, ts REAL, data TEXT,
                     PRIMARY KEY (provider, model))""")
        c.execute("CREATE TABLE IF NOT EXISTS limit_hits (ts REAL, provider TEXT, model TEXT, message TEXT, "
                  "retry REAL)")
        yield c
        c.commit()
    except BaseException:
        c.rollback()
        raise
    finally:
        c.close()


def _limit(name, default):
    try:
        return int(os.getenv(name, default))
    except ValueError:
        return int(default)


def price(provider):
    """(US$ per 1M input tokens, per 1M output tokens) for a provider; 0 unless set in .env."""
    p = provider.upper()
    return float(os.getenv(f"PRICE_{p}_IN", "0") or 0), float(os.getenv(f"PRICE_{p}_OUT", "0") or 0)


def start_run(mode, run_id):
    """Record a new run, or raise RateLimitError if the hourly or daily limit is reached.
    PowerPoint conversions without AI (mode "ppt") are recorded but never limited or counted
    ("ppt-ai", a conversion with the AI rewrite, counts like any other run)."""
    now = time.time()
    with _lock, _conn() as c:
        if mode == "ppt":
            c.execute("INSERT INTO runs VALUES (?, ?, ?)", (now, mode, run_id))
            return
        for window, name, default, label in ((3600, "MAX_RUNS_PER_HOUR", "20", "hour"),
                                             (86400, "MAX_RUNS_PER_DAY", "100", "day")):
            lim = _limit(name, default)
            n = c.execute("SELECT COUNT(*) FROM runs WHERE ts > ? AND mode != 'ppt'", (now - window,)).fetchone()[0]
            if lim and n >= lim:
                oldest = c.execute("SELECT MIN(ts) FROM runs WHERE ts > ? AND mode != 'ppt'",
                                   (now - window,)).fetchone()[0]
                wait = int(oldest + window - now) // 60 + 1
                raise RateLimitError(f"Run limit reached: {lim} decks per {label} ({name} in .env). "
                                     f"Try again in about {wait} minute(s).")
        c.execute("INSERT INTO runs VALUES (?, ?, ?)", (now, mode, run_id))


def wait_for_call_slot():
    """Keep AI calls under MAX_LLM_CALLS_PER_MINUTE by waiting (free tiers reject bursts)."""
    lim = _limit("MAX_LLM_CALLS_PER_MINUTE", "20")
    if not lim:
        return
    while True:
        with _conn() as c:
            rows = c.execute("SELECT ts FROM calls WHERE ts > ? ORDER BY ts", (time.time() - 60,)).fetchall()
        if len(rows) < lim:
            return
        time.sleep(max(1.0, rows[0][0] + 60 - time.time()))


def record_call(provider, model, purpose, tokens_in, tokens_out, seconds, ok, estimated=False):
    with _lock, _conn() as c:
        c.execute("INSERT INTO calls VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
                  (time.time(), provider, model, purpose, int(tokens_in or 0), int(tokens_out or 0),
                   round(seconds, 2), int(bool(ok)), int(bool(estimated))))


def summary(since_seconds=86400):
    """Usage since N seconds ago: totals plus one row per provider/model."""
    since = time.time() - since_seconds
    with _conn() as c:
        rows = c.execute("""SELECT provider, model, COUNT(*), SUM(tokens_in), SUM(tokens_out), SUM(seconds),
                                   SUM(1 - ok) FROM calls WHERE ts > ? GROUP BY provider, model""", (since,)).fetchall()
        runs = c.execute("SELECT COUNT(*) FROM runs WHERE ts > ? AND mode != 'ppt'", (since,)).fetchone()[0]
        runs_hour = c.execute("SELECT COUNT(*) FROM runs WHERE ts > ? AND mode != 'ppt'",
                              (time.time() - 3600,)).fetchone()[0]
    out, total = [], {"calls": 0, "tokens_in": 0, "tokens_out": 0, "cost": 0.0, "failed": 0}
    for prov, model, n, tin, tout, secs, failed in rows:
        pin, pout = price(prov)
        cost = (tin or 0) / 1e6 * pin + (tout or 0) / 1e6 * pout
        out.append({"provider": prov, "model": model, "calls": n, "tokens_in": tin or 0, "tokens_out": tout or 0,
                    "seconds": round(secs or 0, 1), "failed": failed or 0, "cost": round(cost, 4)})
        for k, v in (("calls", n), ("tokens_in", tin or 0), ("tokens_out", tout or 0), ("cost", cost),
                     ("failed", failed or 0)):
            total[k] += v
    total["cost"] = round(total["cost"], 4)
    return {"runs": runs, "runs_last_hour": runs_hour, "total": total, "by_model": out,
            "limits": {"per_hour": _limit("MAX_RUNS_PER_HOUR", "20"), "per_day": _limit("MAX_RUNS_PER_DAY", "100"),
                       "calls_per_minute": _limit("MAX_LLM_CALLS_PER_MINUTE", "20")}}


# ---------- provider quotas ----------
def _seconds(v):
    """'14m24s' / '585ms' / '2h1m3.5s' / '30' -> seconds (None if unknown)."""
    if v is None:
        return None
    v = str(v).strip()
    if re.fullmatch(r"[\d.]+", v):
        return float(v)
    total, found = 0.0, False
    for num, unit in re.findall(r"([\d.]+)(ms|h|m|s)", v):
        total += float(num) * {"ms": 0.001, "h": 3600, "m": 60, "s": 1}[unit]
        found = True
    return total if found else None


def record_headers(provider, model, headers):
    """Store the rate-limit headers a provider sent (Groq, OpenRouter). Other headers are ignored."""
    h = {k.lower(): v for k, v in dict(headers or {}).items() if k.lower().startswith("x-ratelimit-")}
    if not h:
        return
    now = time.time()
    data = {}
    for kind in ("requests", "tokens"):  # Groq: requests = per day, tokens = per minute
        if f"x-ratelimit-limit-{kind}" in h:
            reset = _seconds(h.get(f"x-ratelimit-reset-{kind}"))
            data[kind] = {"limit": int(float(h[f"x-ratelimit-limit-{kind}"])),
                          "remaining": int(float(h.get(f"x-ratelimit-remaining-{kind}", 0))),
                          "reset_at": now + reset if reset is not None else None}
    if "x-ratelimit-limit" in h and "requests" not in data:  # OpenRouter: reset is a time in ms
        reset = h.get("x-ratelimit-reset")
        data["requests"] = {"limit": int(float(h["x-ratelimit-limit"])),
                            "remaining": int(float(h.get("x-ratelimit-remaining", 0))),
                            "reset_at": float(reset) / 1000 if reset else None}
    if data:
        with _lock, _conn() as c:
            c.execute("INSERT OR REPLACE INTO quotas VALUES (?, ?, ?, ?)", (provider, model, now, json.dumps(data)))


def retry_seconds(message, headers=None):
    """How long a 'limit reached' answer asks us to wait (Retry-After header or 'retry in 30s' text)."""
    v = _seconds((headers or {}).get("retry-after")) if headers else None
    if v is None:
        m = re.search(r"retry (?:in|after) ([\d.]+)\s*(ms|s|m|h)?", message or "", re.I)
        if m:
            v = _seconds(m.group(1) + (m.group(2) or "s"))
    return v


def record_limit_hit(provider, model, message, retry=None):
    msg = re.sub(r"\s+", " ", str(message or ""))[:400]
    with _lock, _conn() as c:
        c.execute("INSERT INTO limit_hits VALUES (?, ?, ?, ?, ?)", (time.time(), provider, model, msg, retry))


def _quota_limit(provider, window):
    v = os.getenv(f"QUOTA_{provider.upper()}_PER_{window}", "").strip()
    return int(v) if v.isdigit() and int(v) > 0 else None


def provider_status(providers):
    """One row per provider: what the provider itself reported, configured quotas, use, last limit hit."""
    now = time.time()
    out = []
    with _conn() as c:
        for p in providers:
            q = c.execute("SELECT model, ts, data FROM quotas WHERE provider = ? ORDER BY ts DESC LIMIT 1",
                          (p,)).fetchone()
            day = c.execute("SELECT COUNT(*) FROM calls WHERE provider = ? AND ts > ?", (p, now - 86400)).fetchone()[0]
            minute = c.execute("SELECT COUNT(*) FROM calls WHERE provider = ? AND ts > ?", (p, now - 60)).fetchone()[0]
            hit = c.execute("SELECT ts, model, message, retry FROM limit_hits WHERE provider = ? ORDER BY ts DESC "
                            "LIMIT 1", (p,)).fetchone()
            hits_today = c.execute("SELECT COUNT(*) FROM limit_hits WHERE provider = ? AND ts > ?",
                                   (p, now - 86400)).fetchone()[0]
            row = {"provider": p, "calls_today": day, "calls_last_minute": minute, "reported": None,
                   "per_day": _quota_limit(p, "DAY"), "per_minute": _quota_limit(p, "MINUTE"),
                   "hits_today": hits_today, "last_hit": None}
            if q:
                data = json.loads(q[2])
                for v in data.values():  # a reset time in the past means the counter is full again
                    if v.get("reset_at") and v["reset_at"] < now:
                        v["remaining"], v["reset_in"] = v["limit"], 0
                    else:
                        v["reset_in"] = max(0, v["reset_at"] - now) if v.get("reset_at") else None
                row["reported"] = {"model": q[0], "age": now - q[1], **data}
            if hit:
                row["last_hit"] = {"ago": now - hit[0], "model": hit[1], "message": hit[2], "retry": hit[3]}
            out.append(row)
    return out


def describe(row):
    """Plain-language lines for one provider_status row (used by the UI)."""
    lines, rep = [], row["reported"]
    if rep:
        def _in(sec):
            if sec is None:
                return ""
            return " (full again now)" if sec <= 0 else f", resets in {_dur(sec)}"
        if "requests" in rep:
            r = rep["requests"]
            per = " per day" if row["provider"] == "groq" else ""
            lines.append(f"Requests{per}: {r['remaining']} of {r['limit']} left{_in(r.get('reset_in'))}")
        if "tokens" in rep:
            t = rep["tokens"]
            lines.append(f"Tokens per minute: {t['remaining']:,} of {t['limit']:,} left{_in(t.get('reset_in'))}")
        lines.append(f"Reported by the provider {_dur(rep['age'])} ago for {rep['model']}")
    for key, label, used in (("per_day", "today", row["calls_today"]), ("per_minute", "this minute",
                                                                         row["calls_last_minute"])):
        if row[key]:
            lines.append(f"Requests {label}: {used} of {row[key]} (your QUOTA setting)")
    if not rep and not row["per_day"] and not row["per_minute"]:
        lines.append(f"{row['calls_today']} request(s) today. This provider does not report its quota"
                     + ("" if row["provider"] == "ollama" else
                        f"; set QUOTA_{row['provider'].upper()}_PER_DAY / _PER_MINUTE in .env to track it."))
    if row["last_hit"]:
        h = row["last_hit"]
        lines.append(f"Limit reached {_dur(h['ago'])} ago ({row['hits_today']} time(s) today): {h['message'][:160]}")
    return lines


def _dur(sec):
    sec = int(sec)
    if sec < 60:
        return f"{sec}s"
    if sec < 3600:
        return f"{sec // 60}m {sec % 60:02d}s"
    return f"{sec // 3600}h {sec % 3600 // 60:02d}m"


# ---------- conversion log (PowerPoint -> template) ----------
def _log_table(c):
    c.execute("""CREATE TABLE IF NOT EXISTS conversions (ts REAL, run_id TEXT, file TEXT, template TEXT,
                 slides_in INTEGER, slides_out INTEGER, score REAL, missing INTEGER, added INTEGER,
                 pictures_failed INTEGER, ocr_not_found INTEGER, seconds REAL, status TEXT, error TEXT,
                 mode TEXT, output TEXT)""")


def log_conversion(run_id, file="", template="", slides_in=0, slides_out=0, score=None, missing=0, added=0,
                   pictures_failed=0, ocr_not_found=0, seconds=0.0, status="ok", error="", mode="exact",
                   output=""):
    """One row per finished or failed conversion (shown in the Conversion log tab)."""
    with _lock, _conn() as c:
        _log_table(c)
        c.execute("INSERT INTO conversions VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                  (time.time(), run_id, file, template, slides_in, slides_out, score, missing, added,
                   pictures_failed, ocr_not_found, seconds, status, error[:500], mode, output))


def conversions(limit=500):
    with _lock, _conn() as c:
        _log_table(c)
        cols = [d[1] for d in c.execute("PRAGMA table_info(conversions)").fetchall()]
        rows = c.execute("SELECT * FROM conversions ORDER BY ts DESC LIMIT ?", (limit,)).fetchall()
    return [dict(zip(cols, r)) for r in rows]
